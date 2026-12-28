//
// Implementation of the context-aware information predicates. See
// `eval/info_lazy.h` for the semantics each function advertises.
//
// The family deliberately rides the lazy seam because every entry
// inspects information the eager path would erase:
//   * ISFORMULA needs the bound Sheet's `formula_text` for the
//     referenced cell — an evaluated reference is just a `Value`.
//   * ISREF branches on the AST node kind (and, for calls, on whether
//     the call is in the reference-returning set).
//   * SHEET / SHEETS consult `Workbook::sheet_index_by_name` and the bound
//     current-sheet pointer held on `EvalContext`.

#include "eval/info_lazy.h"

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "eval/a1_parse.h"
#include "eval/array_alloc.h"
#include "eval/builtin_names.h"
#include "eval/coerce.h"
#include "eval/datetime_lazy.h"
#include "eval/element_lift_scope.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/formula_localize.h"
#include "eval/function_registry.h"
#include "eval/group_element.h"
#include "eval/implicit_intersection.h"
#include "eval/lazy_impls.h"
#include "eval/name_env.h"
#include "eval/range_resolvers.h"
#include "eval/reference/deref.h"
#include "eval/reference/ref_value.h"
#include "eval/scalar_args.h"
#include "eval/tree_walker/dispatch.h"
#include "excel_locale.h"
#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "parser/reference.h"
#include "parser/structured_ref_spelling.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/text_ops.h"
#include "value.h"
#include "version.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// Hangul has no CP932 mapping, so Windows ja-JP stores each such character as the single byte '?'.
bool is_hangul(std::uint32_t cp) noexcept {
  return (cp >= 0x1100u && cp <= 0x11FFu) || (cp >= 0x3130u && cp <= 0x318Fu) || (cp >= 0xA960u && cp <= 0xA97Fu) ||
         (cp >= 0xAC00u && cp <= 0xD7FFu);
}

// Returns true when `node` is a static reference-shaped AST. Does NOT
// include reference-returning calls (`is_reference_call_name`) or a spill
// reference (`A1#`); those need evaluation to confirm they produce a ref at
// runtime.
//
// A bare `NameRef` is not ref-shaped here: whether a name stands for a
// reference is known only from its evaluation (`eval_node_ref`).
bool is_static_reference_shape(const parser::AstNode& node) noexcept {
  switch (node.kind()) {
    case parser::NodeKind::Ref:
    case parser::NodeKind::RangeOp:
    case parser::NodeKind::StructuredRef:
      return true;
    case parser::NodeKind::ExternalRef:
      // A cell or range on one sheet of another workbook. Neither the
      // `[Book]!Name` form nor a 3-D span is, as for a local `Ref3D`.
      return node.as_external_ref_name().empty() && node.as_external_ref_sheet_end().empty();
    default:
      return false;
  }
}

// True when `node` is a `:` chain with a name operand (`A1:nm`, `Sheet1:Sheet2!nm`, `A1:[1]!nm`), which stands for
// a reference only if its operands resolve to one area.
bool is_range_with_name_operand(const parser::AstNode& node) noexcept {
  if (node.kind() != parser::NodeKind::RangeOp) {
    return false;
  }
  for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
    const parser::AstNode& operand = node.as_range_operand(i);
    if (operand.kind() == parser::NodeKind::NameRef ||
        (operand.kind() == parser::NodeKind::ExternalRef && !operand.as_external_ref_name().empty())) {
      return true;
    }
  }
  return false;
}

// N's coercion of one value: a number as it is, TRUE / FALSE as 1 / 0, an
// error as it is, and anything else (text, blank) as 0. Text is never parsed.
Value number_of(const Value& v) {
  switch (v.kind()) {
    case ValueKind::Number:
    case ValueKind::Error:
      return v;
    case ValueKind::Bool:
      return Value::number(v.as_boolean() ? 1.0 : 0.0);
    case ValueKind::Text:
    case ValueKind::Blank:
      return Value::number(0.0);
    case ValueKind::Array:
    case ValueKind::Ref:
    case ValueKind::Lambda:
    case ValueKind::Picture:
      return Value::error(ErrorCode::Value);
  }
  return Value::error(ErrorCode::Value);
}

// T's coercion of one value: text and errors as they are, a picture as
// #VALUE!, anything else as "".
Value text_of(const Value& v) {
  if (v.is_text() || v.is_error()) {
    return v;
  }
  if (v.is_picture() || v.is_lambda()) {
    return Value::error(ErrorCode::Value);
  }
  return Value::text({});
}

// Shared body of N and T. A reference argument reads the first cell of its
// first area rather than each of its cells, and a 3-D reference is #VALUE!;
// any other argument is evaluated, and an array result is coerced element by
// element.
Value eval_first_cell_coercion(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                               const EvalContext& ctx, Value (*coerce)(const Value&)) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  const parser::AstNode& target = call.as_call_arg(0);
  Value v = eval_node_ref(target, arena, registry, ctx);
  if (v.is_ref()) {
    switch (v.ref_form()) {
      case RefForm::kArea:
      case RefForm::kUnion:
        return coerce(deref_top_left(v, arena, registry, ctx, ReadCount::kCounted));
      case RefForm::kSpan3D:
        return Value::error(ErrorCode::Value);
      case RefForm::kGrid:
        v = eval_node(target, arena, registry, ctx);
        break;
    }
  }
  if (!v.is_array()) {
    return coerce(v);
  }
  // A GROUPBY / PIVOTBY group cell reads as the group's top-left value.
  return map_array_with(
      *v.as_array(), [coerce](const Value& cell) { return coerce(nested_stand_in(NestedElement::kTopLeft, cell)); },
      arena);
}

// Locates `sheet` inside `workbook` by pointer identity and returns
// the 1-based sheet number on success, 0 on failure. Pointer identity
// is sufficient because `EvalContext` holds a raw pointer into the
// workbook's own vector; if the caller ever constructs a context with
// a sheet owned by a *different* workbook this returns 0 and SHEET
// surfaces `#N/A`, which is a safe degradation.
std::size_t find_sheet_index(const Workbook& workbook, const Sheet& sheet) noexcept {
  const std::size_t count = workbook.sheet_count();
  for (std::size_t i = 0; i < count; ++i) {
    if (&workbook.sheet(i) == &sheet) {
      return i + 1;
    }
  }
  return 0;
}

// The bounded rectangle a reference argument denotes, on one sheet.
struct ReferenceRect {
  const Sheet* sheet = nullptr;
  std::uint32_t top = 0;
  std::uint32_t left = 0;
  std::uint32_t bottom = 0;
  std::uint32_t right = 0;
};

// Fails with the error the reference evaluates to, origin handle included.
Expected<ReferenceRect, Value> resolve_reference_rect(const parser::AstNode& node, Arena& arena,
                                                      const FunctionRegistry& registry, const EvalContext& ctx) {
  std::string_view sheet_name;
  ReferenceRect rect;
  if (node.kind() == parser::NodeKind::Ref && !node.as_ref().is_full_col && !node.as_ref().is_full_row) {
    const parser::Reference& ref = node.as_ref();
    sheet_name = ref.sheet;
    rect.top = rect.bottom = ref.row;
    rect.left = rect.right = ref.col;
  } else if (node.kind() == parser::NodeKind::RangeOp || node.kind() == parser::NodeKind::IntersectOp ||
             node.kind() == parser::NodeKind::Ref || is_reference_producer(node)) {
    RefArea area{};
    Value err = Value::blank();
    if (!eval_reference_area(node, arena, registry, ctx, &sheet_name, &area, &err)) {
      return err;
    }
    rect.top = area.row_first;
    rect.bottom = area.row_last;
    rect.left = area.col_first;
    rect.right = area.col_last;
  } else {
    // A reference argument that failed is given as a literal of its error.
    const bool failed = node.kind() == parser::NodeKind::Literal && node.as_literal().is_error();
    return failed ? node.as_literal() : Value::error(ErrorCode::Value);
  }
  rect.sheet = ctx.sheet_for_qualifier(sheet_name);
  if (rect.sheet == nullptr) {
    return Value::error(ctx.current_sheet() == nullptr ? ErrorCode::Name : ErrorCode::Ref);
  }
  return rect;
}

// `at(row, col)` for the one cell of `rect`, or an array of it over each cell.
template <typename At>
Value map_reference_rect(const ReferenceRect& rect, Arena& arena, const At& at) {
  if (rect.top == rect.bottom && rect.left == rect.right) {
    return at(rect.top, rect.left);
  }
  note_element_lift();
  const std::uint32_t rows = rect.bottom - rect.top + 1U;
  const std::uint32_t cols = rect.right - rect.left + 1U;
  return build_derived_array_value(rows, cols, arena, [&](Value* cells) {
    for (std::uint32_t r = 0; r < rows; ++r) {
      for (std::uint32_t c = 0; c < cols; ++c) {
        cells[static_cast<std::size_t>(r) * cols + c] = at(rect.top + r, rect.left + c);
      }
    }
  });
}

// The cell holding the formula shown at `(row, col)`: the cell itself, or
// for a cell inside a legacy array formula block, the block's anchor.
const Cell* formula_cell_at(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = sheet.cell_at(row, col);
  if (cell != nullptr && !cell->formula_text.empty()) {
    return cell;
  }
  const std::optional<SpillFootprint> block = sheet.array_block_covering(row, col);
  return block.has_value() ? sheet.cell_at(block->anchor_row, block->anchor_col) : cell;
}

// FORMULATEXT of cell `(row, col)` of `sheet`.
Value formula_text_at(const Sheet& sheet, std::uint32_t row, std::uint32_t col, Arena& arena, const EvalContext& ctx) {
  const Cell* cell = formula_cell_at(sheet, row, col);
  if (cell == nullptr || cell->formula_text.empty()) {
    // A data table's result cell shows its `TABLE()` formula, braced like a legacy array.
    if (const DataTable* table = sheet.data_table_covering(row, col); table != nullptr) {
      const std::string shown =
          "{" + localize_formula_text(data_table_formula_text(*table), current_eval_profile()) + "}";
      const std::string_view interned = arena.intern(shown);
      return interned.empty() ? Value::error(ErrorCode::Value) : Value::text(interned);
    }
    // No formula in the target cell (blank, value-only, or missing
    // slot). Excel 365 answers `#N/A`.
    return Value::error(ErrorCode::NA);
  }
  // Show the formula as typed: storage prefixes are stripped outside string
  // literals and only at identifier boundaries.
  const std::string stripped =
      parser::strip_storage_prefixes(cell->formula_text, /*known=*/nullptr, &builtin_on_every_host);
  // Structured references show as the target cell's table displays them.
  const Workbook* wb = ctx.workbook();
  std::string_view own_table;
  if (wb != nullptr) {
    if (const std::size_t sheet_number = find_sheet_index(*wb, sheet); sheet_number != 0) {
      if (const auto table = wb->table_containing(sheet_number - 1, row, col)) {
        own_table = wb->tables()[*table].display_name;
      }
    }
  }
  const std::optional<sheet_names::NameList> table_list =
      own_table.empty() ? std::nullopt
                        : std::optional<sheet_names::NameList>(sheet_names::table_name_list(wb->tables()));
  std::string shown =
      localize_formula_text(parser::display_structured_refs(stripped, own_table, table_list ? &*table_list : nullptr),
                            current_eval_profile());
  // Book qualifiers show as in the formula bar.
  if (wb != nullptr && wb->spells_book_qualifiers(shown)) {
    shown = wb->spell_book_qualifiers(shown);
  }
  // Cell-shaped names show bare or quoted (`B1`, `'B2'`); last, so the localizer never sees the quotes.
  shown = parser::spell_names_for_display(shown);
  // A legacy array formula shows in braces.
  if (cell->array_block_rows != 0U) {
    shown.insert(shown.begin(), '{');
    shown.push_back('}');
  }
  const std::string_view copy = arena.intern(shown);
  if (copy.empty() && !shown.empty()) {
    return Value::error(ErrorCode::Value);
  }
  return Value::text(copy);
}

}  // namespace

Value eval_isformula_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                          const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  // A name stands for the reference it is bound to (`=LET(c, A1, ISFORMULA(c))`); one standing for a value
  // (`=LET(x, 5, ISFORMULA(x))`) is #VALUE!, as a value argument is.
  // A reference argument giving a value or an array is #VALUE! too; one that fails is its error.
  // The cells are read for their formulas, which order nothing and close no cycle: a formula
  // edit there wakes this reader through the recalc engine's observers instead.
  ASSIGN_OR_RETURN(auto target, resolve_reference_rect(call.as_call_arg(0), arena, registry, ctx.without_area_reads()));
  const Sheet& sheet = *target.sheet;
  return map_reference_rect(target, arena, [&](std::uint32_t row, std::uint32_t col) {
    const Cell* cell = formula_cell_at(sheet, row, col);
    return Value::boolean(((cell != nullptr) && !cell->formula_text.empty()) ||
                          sheet.data_table_covering(row, col) != nullptr);
  });
}

Value eval_formulatext_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  // Read for formulas only, as ISFORMULA's argument.
  ASSIGN_OR_RETURN(auto target, resolve_reference_rect(call.as_call_arg(0), arena, registry, ctx.without_area_reads()));
  const Sheet& sheet = *target.sheet;
  return map_reference_rect(target, arena, [&](std::uint32_t row, std::uint32_t col) {
    return formula_text_at(sheet, row, col, arena, ctx);
  });
}

namespace {

// INFO("recalc") per locale: the words for automatic and for manual calculation.
struct RecalcWords {
  std::string_view automatic;
  std::string_view manual;
};

// Indexed by `ExcelLocale`. Mac Excel 365 words per UI locale; only the ja-JP and en-US automatic words are captured.
// The zh-CN manual word ends in a space.
constexpr std::array<RecalcWords, 14> kRecalcWords{{
    {"自動", "手動"},
    {"Automatic", "Manual"},
    {"Automatisch", "Manuell"},
    {"Automatique", "Sur ordre"},
    {"自动", "手动 "},
    {"자동", "수동"},
    {"อัตโนมัติ", "ด้วยตนเอง"},
    {"Automáticamente", "Manual"},
    {"Automáticamente", "Manual"},
    {"Automático", "Manual"},
    {"Автоматически", "Вручную"},
    {"自動", "手動"},
    {"Automatico", "Manuale"},
    {"Automatisch", "Handmatig"},
}};
static_assert(kRecalcWords.size() == static_cast<std::size_t>(ExcelLocale::kNlNL) + 1U);

// INFO("origin"): `$A:` and the absolute address of the scroll origin of the active sheet's view.
std::string window_origin(const Workbook* workbook) {
  parser::Reference origin{};
  if (workbook != nullptr) {
    const refs_internal::A1Parse stored =
        refs_internal::parse_a1_ref(workbook->sheet(workbook->active_sheet()).view().top_left_cell);
    if (stored.valid) {
      origin.row = stored.row;
      origin.col = stored.col;
    }
  }
  origin.row_abs = true;
  origin.col_abs = true;
  return "$A:" + parser::format_a1(origin);
}

// INFO of one `type_text`; `directory` is Excel's current directory when the location of `workbook` gives it.
Value info_of(const Value& type_text, const Workbook* workbook, const std::optional<std::string>& directory,
              Arena& arena) {
  if (type_text.is_error()) {
    return type_text;
  }
  // A number coerces to its text ("5"), which names no info_type.
  auto text = coerce_to_text(type_text);
  if (!text) {
    return Value::error(text.error());
  }
  const std::string_view key = text.value();
  if (strings::case_insensitive_eq(key, "directory")) {
    if (!directory) {
      return Value::text("/");
    }
    std::string with_slash = *directory;
    with_slash.push_back('/');
    return Value::text(arena.intern(with_slash));
  }
  if (strings::case_insensitive_eq(key, "numfile")) {
    // The single bound workbook counts as one open file.
    return Value::number(1.0);
  }
  if (strings::case_insensitive_eq(key, "origin")) {
    return Value::text(arena.intern(window_origin(workbook)));
  }
  if (strings::case_insensitive_eq(key, "osversion")) {
    return Value::text("Formulon");
  }
  if (strings::case_insensitive_eq(key, "recalc")) {
    const bool manual = workbook != nullptr && workbook->calc_mode() == CalcMode::kManual;
    const RecalcWords& words = kRecalcWords[static_cast<std::size_t>(current_eval_profile().locale)];
    return Value::text(manual ? words.manual : words.automatic);
  }
  if (strings::case_insensitive_eq(key, "release")) {
    return Value::text("Formulon " FORMULON_VERSION_STRING);
  }
  if (strings::case_insensitive_eq(key, "system")) {
    return Value::text("pcdos");
  }
  if (strings::case_insensitive_eq(key, "memavail") || strings::case_insensitive_eq(key, "memused") ||
      strings::case_insensitive_eq(key, "totmem")) {
    return Value::error(ErrorCode::NA);
  }
  return Value::error(ErrorCode::Value);
}

}  // namespace

Value eval_info_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  const Workbook* workbook = ctx.workbook();
  const std::optional<std::string> directory =
      workbook != nullptr ? app_current_directory(workbook->location()) : std::nullopt;
  const Value arg = eval_node(call.as_call_arg(0), arena, registry, ctx);
  if (arg.is_array()) {
    return map_array_with(
        *arg.as_array(), [&](const Value& v) { return info_of(v, workbook, directory, arena); }, arena);
  }
  return info_of(arg, workbook, directory, arena);
}

Value eval_n_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  return eval_first_cell_coercion(call, arena, registry, ctx, &number_of);
}

Value eval_t_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  return eval_first_cell_coercion(call, arena, registry, ctx, &text_of);
}

Value eval_isref_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  const parser::AstNode& arg = call.as_call_arg(0);
  if (is_static_reference_shape(arg) && !is_range_with_name_operand(arg)) {
    return Value::boolean(true);
  }
  // A name is a reference when it stands for one (`=LET(r, A1, ISREF(r))`), not when it stands for a value
  // (`=LET(x, 5, ISREF(x))`); an evaluated argument is one when it holds an area or a union, not a grid.
  // A union expression is one when it evaluates to a union: `ISREF((A1:A2,C1:C2))` is TRUE, while a 3-D operand
  // makes the union an error and the answer FALSE. An intersection is one when its ranges overlap; disjoint is #NULL!.
  // A spill reference is one only while its cell anchors a spill, blocked or not: `ISREF(C1#)` over a plain value is
  // FALSE.
  // A `:` chain over names is a reference when its operands resolve to one area on one sheet; the answer never
  // depends on the cells' values.
  if (is_range_with_name_operand(arg)) {
    std::string_view sheet;
    std::uint32_t top = 0;
    std::uint32_t left = 0;
    std::uint32_t bottom = 0;
    std::uint32_t right = 0;
    ErrorCode err = ErrorCode::Value;
    return Value::boolean(resolve_range_endpoints(arg, arena, registry, ctx.without_area_reads(), &sheet, &top, &left,
                                                  &bottom, &right, &err, EndpointRead::kKindOnly));
  }
  if (is_evaluated_reference(arg) || arg.kind() == parser::NodeKind::Literal ||
      arg.kind() == parser::NodeKind::UnionOp || arg.kind() == parser::NodeKind::IntersectOp ||
      arg.kind() == parser::NodeKind::SpillRef) {
    const Value v = arg.kind() == parser::NodeKind::Literal
                        ? arg.as_literal()
                        : eval_node_ref(arg, arena, registry, ctx.without_area_reads());
    return Value::boolean(v.is_ref() && (v.ref_form() == RefForm::kArea || v.ref_form() == RefForm::kUnion));
  }
  if (arg.kind() == parser::NodeKind::Call && is_reference_call_name(arg.as_call_name())) {
    // Reference-returning calls must actually produce a non-error
    // result to count as "ref". E.g. `ISREF(INDIRECT("not a ref"))`
    // is FALSE because INDIRECT surfaces `#REF!`.
    std::string_view sheet;
    Value err = Value::blank();
    RefArea area{};
    return Value::boolean(eval_reference_area(arg, arena, registry, ctx.without_area_reads(), &sheet, &area, &err));
  }
  return Value::boolean(false);
}

Value eval_type_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  const Value v = read_one_value(eval_node(call.as_call_arg(0), arena, registry, ctx));
  switch (v.kind()) {
    case ValueKind::Number:
    case ValueKind::Blank:
      return Value::number(1.0);
    case ValueKind::Text:
      return Value::number(2.0);
    case ValueKind::Bool:
      return Value::number(4.0);
    case ValueKind::Error:
      return Value::number(16.0);
    case ValueKind::Array:
      return Value::number(64.0);
    case ValueKind::Lambda:
    case ValueKind::Picture:
      return Value::number(128.0);
    case ValueKind::Ref:
      break;
  }
  return Value::error(ErrorCode::Value);
}

Value eval_sheet_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity > 1U) {
    return Value::error(ErrorCode::Value);
  }
  const Sheet* current = ctx.current_sheet();
  const Workbook* wb = ctx.workbook();

  const auto current_sheet_number = [&]() -> Value {
    if (current == nullptr) {
      return Value::error(ErrorCode::Value);
    }
    if (wb == nullptr) {
      // Bound only to a Sheet, no workbook. Convention: single sheet = 1.
      return Value::number(1.0);
    }
    const std::size_t idx = find_sheet_index(*wb, *current);
    return idx == 0 ? Value::error(ErrorCode::Value) : Value::number(static_cast<double>(idx));
  };
  const auto named_sheet_number = [&](std::string_view name) -> Value {
    if (wb == nullptr) {
      return Value::error(ErrorCode::NA);
    }
    const std::size_t idx = wb->sheet_index_by_name(name);
    return idx == Workbook::kNoSheet ? Value::error(ErrorCode::NA) : Value::number(static_cast<double>(idx + 1));
  };

  // 0-arity: number of the currently-bound sheet.
  if (arity == 0U) {
    return current_sheet_number();
  }

  const parser::AstNode& arg = call.as_call_arg(0);

  // Reference AST: the answer is determined by the sheet qualifier
  // without needing to evaluate the reference.
  std::string_view sheet_qualifier;
  bool have_ref_shape = false;
  const parser::AstNode& given = evaluated_reference_node(arg, arena, registry, ctx);
  if (is_evaluated_reference(arg)) {
    // A name, table reference, LET, lambda call or `@` standing for a reference, one area or a union, names its
    // sheet; one standing for a value is read below.
    Value err = Value::blank();
    have_ref_shape = eval_reference_sheet(given, arena, registry, ctx, &sheet_qualifier, &err);
  } else if (arg.kind() == parser::NodeKind::Ref) {
    sheet_qualifier = arg.as_ref().sheet;
    have_ref_shape = true;
  } else if (arg.kind() == parser::NodeKind::RangeOp &&
             !parser::any_child_node(
                 arg, [](const parser::AstNode& operand) { return operand.kind() != parser::NodeKind::Ref; })) {
    sheet_qualifier = arg.as_range_operand(0).as_ref().sheet;
    have_ref_shape = true;
  } else if (is_reference_producer(arg) || arg.kind() == parser::NodeKind::RangeOp ||
             arg.kind() == parser::NodeKind::IntersectOp || arg.kind() == parser::NodeKind::UnionOp) {
    // A spill reference, a call that returns a reference, a range with a computed end, an intersection or a union
    // names that reference's sheet (`SHEET(A1#)`, `SHEET(INDEX(S2!A:A,3):S2!A5)`, `SHEET(S2!A1:B2 S2!B2)`,
    // `SHEET((A1,C1))`); one that fails answers its error, and one that returns a value is read below.
    Value err = Value::blank();
    have_ref_shape = eval_reference_sheet(given, arena, registry, ctx, &sheet_qualifier, &err);
    if (!have_ref_shape && err.as_error() != ErrorCode::Value) {
      return err;
    }
  }
  if (have_ref_shape) {
    if (sheet_qualifier.empty()) {
      // Unqualified ref — same sheet as the host context.
      return current_sheet_number();
    }
    // Qualified ref — must have a workbook to look up the qualifier.
    return named_sheet_number(sheet_qualifier);
  }

  // Non-reference AST: a value coercing to text is a sheet-name lookup, any
  // other is `#VALUE!`. An array, whatever it holds, is one #N/A: Excel does
  // not look up its elements.
  const Value v = eval_node(given, arena, registry, ctx);
  if (v.is_error()) {
    return v;
  }
  if (v.is_array()) {
    return Value::error(ErrorCode::NA);
  }
  auto text_e = coerce_to_text(v);
  return text_e ? named_sheet_number(text_e.value()) : Value::error(ErrorCode::Value);
}

Value eval_single_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  const parser::AstNode& arg = call.as_call_arg(0);

  // Share the `@`-operator (NodeKind::ImplicitIntersection) projection so the
  // two spellings cannot drift on which operand shapes project or on which
  // cell they land: every reference that declares a rectangle — bounded
  // `Ref:Ref`, full-axis `Ref:Ref`, and the single `Ref` the parser folds
  // `A:A` / `1:1` into — goes through one projection. Out-of-axis formula
  // cells surface `#VALUE!`, matching the `@` operator's documented
  // behaviour.
  if (ctx.projects_intersection()) {
    parser::Reference target{};
    switch (project_implicit_intersection(arg, ctx.formula_row(), ctx.formula_col(), &target, ctx.workbook())) {
      case IntersectionProjection::kCell:
        return ctx.resolve_ref(target, arena, registry);
      case IntersectionProjection::kNoCell:
        return Value::error(ErrorCode::Value);
      case IntersectionProjection::kNotStaticReference:
        break;
    }
    if (Value projected = Value::blank(); project_reference_result(arg, arena, registry, ctx, &projected)) {
      return projected;
    }
  } else if (arg.kind() == parser::NodeKind::RangeOp && !ctx.intersection_at_top_left()) {
    // Without a bound formula cell there is no row/col to project onto.
    return Value::error(ErrorCode::Value);
  }

  // Calls, spill references, and other non-range array expressions do not
  // retain coordinates to project. Both spellings take the top-left element.
  return implicit_intersect_value(eval_node(arg, arena, registry, ctx));
}

Value eval_sheets_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity > 1U) {
    return Value::error(ErrorCode::Value);
  }
  const Workbook* wb = ctx.workbook();

  if (arity == 0U) {
    // Total sheets in the workbook. No workbook -> degrade to 1, which
    // matches the "bound to a single Sheet" context shape.
    if (wb == nullptr) {
      return Value::number(1.0);
    }
    return Value::number(static_cast<double>(wb->sheet_count()));
  }

  const parser::AstNode& arg = call.as_call_arg(0);
  // A 3-D span counts every tab between its ends, whatever kind of sheet.
  if (arg.kind() == parser::NodeKind::Ref3D) {
    const std::size_t first = wb != nullptr ? wb->sheet_index_by_name(arg.as_ref3d_sheet_begin()) : Workbook::kNoSheet;
    const std::size_t last = wb != nullptr ? wb->sheet_index_by_name(arg.as_ref3d_sheet_end()) : Workbook::kNoSheet;
    if (first == Workbook::kNoSheet || last == Workbook::kNoSheet) {
      return Value::error(ErrorCode::Ref);
    }
    return Value::number(static_cast<double>((first < last ? last - first : first - last) + 1U));
  }
  // A single-sheet reference counts one sheet.
  if (arg.kind() == parser::NodeKind::Ref || arg.kind() == parser::NodeKind::StructuredRef) {
    return Value::number(1.0);
  }
  // A range is evaluated first: an endpoint that fails (an undefined name is #NAME?) is its error.
  if (arg.kind() == parser::NodeKind::RangeOp) {
    std::string_view sheet;
    Value err = Value::blank();
    // Only the shape is read.
    return eval_reference_sheet(arg, arena, registry, ctx.without_area_reads(), &sheet, &err) ? Value::number(1.0)
                                                                                              : err;
  }
  // A call is evaluated once: a reference it gives is measured as below, a value is the argument.
  if (arg.kind() == parser::NodeKind::Call && is_reference_producer(arg)) {
    const Value given = eval_node_ref(arg, arena, registry, ctx);
    if (!given.is_ref()) {
      return given.is_error() ? given : Value::error(ErrorCode::NA);
    }
    std::string_view sheet;
    RefArea area{};
    if (one_area_of(given, ctx.without_area_reads(), &sheet, &area)) {
      return Value::number(1.0);
    }
  }
  // A name, LET binding, spill reference, reference-returning call, intersection or union that evaluates to a
  // reference on one sheet, one area or several, counts that sheet; anything else is read below.
  if (is_reference_producer(arg) || arg.kind() == parser::NodeKind::IntersectOp ||
      arg.kind() == parser::NodeKind::UnionOp) {
    std::string_view sheet;
    Value err = Value::blank();
    if (eval_reference_sheet(arg, arena, registry, ctx.without_area_reads(), &sheet, &err)) {
      return Value::number(1.0);
    }
  }
  // Fall through: evaluate to surface errors, then reject non-references.
  // Mac Excel 365 surfaces `#N/A` here (not `#VALUE!`), matching Excel's
  // treatment of SHEETS("not a ref") as a missing-sheet lookup.
  const Value v = eval_node(arg, arena, registry, ctx);
  if (v.is_error()) {
    return v;
  }
  return Value::error(ErrorCode::NA);
}

// Windows ja-JP CODE: U+9AD9 (hashigo-daka) reads as its vendor-extension code,
// and anything the code page cannot hold reads as '?'.
constexpr std::uint32_t kHashigoTakaCodepoint = 0x9AD9u;
constexpr double kHashigoTakaCode = 38526.0;
constexpr double kUnmappableCode = 63.0;

namespace {

// CODE of one value under the workbook's profile.
Value code_of(const Value& arg, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  const ExcelProfile profile = ctx.excel_profile();
  if (profile.host == ExcelHost::kWin365 && sbcs_codepage(profile) == SbcsCodepage::kCp932) {
    ASSIGN_OR_RETURN_WITH(auto text, coerce_to_text(arg), Value::error);
    if (text.empty()) {
      return Value::error(ErrorCode::Value);
    }
    const Utf8DecodeResult decoded = decode_first_utf8_codepoint(text);
    if (!decoded.valid) {
      return Value::error(ErrorCode::Value);
    }
    if (decoded.codepoint == kHashigoTakaCodepoint) {
      return Value::number(kHashigoTakaCode);
    }
    if (decoded.codepoint > 0xFFFFu || is_hangul(decoded.codepoint)) {
      return Value::number(kUnmappableCode);
    }
  }
  const FunctionDef* def = registry.lookup("CODE");
  if (def == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return def->impl(&arg, 1U, arena);
}

// LENB of one value under the workbook's profile.
Value lenb_of(const Value& arg, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  const ExcelProfile profile = ctx.excel_profile();
  if (profile.host == ExcelHost::kWin365 && locale_facts(profile).dbcs_codepage != DbcsCodepage::kNone) {
    ASSIGN_OR_RETURN_WITH(auto text, coerce_to_text(arg), Value::error);
    const DbcsCodepage dbcs_codepage = locale_facts(profile).dbcs_codepage;
    std::uint64_t bytes = 0;
    std::size_t i = 0;
    while (i < text.size()) {
      std::size_t step = 0;
      const std::uint32_t cp = decode_utf8_step(text, i, &step);
      if (step == 0U) {
        break;
      }
      if (step == 1U && cp == 0xFFFDu) {
        bytes += 1U;
      } else if (cp <= 0x00FFu || (cp >= 0xFF61u && cp <= 0xFF9Fu) ||
                 (is_hangul(cp) && dbcs_codepage == DbcsCodepage::kJis0208)) {
        bytes += 1U;
      } else {
        bytes += 2U;
      }
      i += step;
    }
    return Value::number(static_cast<double>(bytes));
  }
  const FunctionDef* def = registry.lookup("LENB");
  if (def == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return def->impl(&arg, 1U, arena);
}

// A one-argument text function of the profile, lifted element by element over
// an array argument.
template <Value (*Cell)(const Value&, Arena&, const FunctionRegistry&, const EvalContext&)>
Value eval_lifted_text_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                            const EvalContext& ctx) {
  if (call.as_call_arity() != 1U) {
    return Value::error(ErrorCode::Value);
  }
  const Value arg = eval_node(call.as_call_arg(0), arena, registry, ctx);
  if (arg.is_error()) {
    return arg;
  }
  return lift_over_array_args(&arg, 1U, arena,
                              [&](const Value* a, std::uint32_t /*n*/) { return Cell(a[0], arena, registry, ctx); });
}

}  // namespace

Value eval_code_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  return eval_lifted_text_lazy<&code_of>(call, arena, registry, ctx);
}

Value eval_lenb_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  return eval_lifted_text_lazy<&lenb_of>(call, arena, registry, ctx);
}

Value eval_weeknum_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  if (arity < 1U || arity > 2U) {
    return Value::error(ErrorCode::Value);
  }
  // The first argument error, a rejected boolean or omitted serial among them, is the result.
  std::vector<Value> args;
  std::optional<ErrorOriginSnapshot> error_arg_origin;
  eval_scalar_call_args(call, 1U, 2U, 0U, arena, registry, ctx, args, error_arg_origin);
  if (const Value* err = reported_error_arg(args.data(), static_cast<std::uint32_t>(args.size()), false);
      err != nullptr) {
    restore_error_origin(*error_arg_origin);
    return *err;
  }
  // WEEKNUM is date1904-sensitive and no longer in the eager registry; reach
  // its shared calendar impl through `find_date_entry` and thread the
  // workbook epoch. An unsupported return_type is #NUM! there, as Windows
  // Excel 365 reports it (Mac Excel falls back to type 1).
  const DateEntry* entry = find_date_entry("WEEKNUM");
  if (entry == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  const bool date1904 = ctx.date1904();
  return lift_over_array_args(args.data(), static_cast<std::uint32_t>(args.size()), arena,
                              [&](const Value* a, std::uint32_t n) { return entry->impl(a, n, arena, date1904); });
}

namespace {

// Windows ja-JP writes a format's `\` as a literal ¥ rather than an escape
// (text_format.text_backslash_escape); an array of formats is rewritten per element.
Value backslash_as_yen(const Value& fmt, Arena& arena) {
  if (fmt.is_array()) {
    return map_array_with(
        *fmt.as_array(), [&arena](const Value& cell) { return backslash_as_yen(cell, arena); }, arena);
  }
  if (!fmt.is_text() || fmt.as_text().find('\\') == std::string_view::npos) {
    return fmt;
  }
  std::string rewritten;
  rewritten.reserve(fmt.as_text().size() + 4U);
  for (const char ch : fmt.as_text()) {
    if (ch == '\\') {
      rewritten += "\xC2\xA5";
    } else {
      rewritten.push_back(ch);
    }
  }
  return Value::text(arena.intern(rewritten));
}

}  // namespace

Value eval_text_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  if (call.as_call_arity() != 2U) {
    return Value::error(ErrorCode::Value);
  }
  Value args[2] = {eval_node(call.as_call_arg(0), arena, registry, ctx),
                   eval_node(call.as_call_arg(1), arena, registry, ctx)};
  if (args[0].is_error()) {
    return args[0];
  }
  if (args[1].is_error()) {
    return args[1];
  }
  const ExcelProfile profile = ctx.excel_profile();
  if (profile.host == ExcelHost::kWin365 && sbcs_codepage(profile) == SbcsCodepage::kCp932) {
    args[1] = backslash_as_yen(args[1], arena);
  }
  // TEXT is date1904-sensitive (date format codes read the workbook epoch),
  // so it is served through the shared ctx-date1904 lookup rather than the
  // eager registry; thread the workbook epoch into the impl.
  const DateEntry* entry = find_date_entry("TEXT");
  if (entry == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return invoke_date_entry(*entry, args, 2U, arena, ctx.date1904(), ctx.wall_clock());
}

}  // namespace eval
}  // namespace formulon
