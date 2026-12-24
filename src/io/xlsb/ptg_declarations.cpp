//
// Implementation of the name / sheet-range collection pass declared in
// `io/xlsb/ptg_writer.h`: which `BrtName` and `BrtExternSheet` entries a
// formula's Ptg encoding will resolve through.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "io/future_functions.h"
#include "io/xlsb/ptg_list.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/ptg_writer.h"
#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "parser/func_id_table.h"
#include "parser/reference.h"
#include "sheet_name.h"
#include "utils/strings.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

/// Recursion helper for `collect_ptg_names`: adds `name` to `names` (and
/// marks it in `seen`) unless already present; true when it was added.
bool AddName(std::string_view name, std::vector<std::string>& names, NameSet& seen) {
  std::string owned(name);
  if (!seen.insert(owned).second) {
    return false;
  }
  names.push_back(std::move(owned));
  return true;
}

/// Packs an XTI into a single dedupe key. Sheet indices stay below 2^19,
/// so 20 bits each keep `kXtiNoSheet` and `kXtiDeletedSheet` distinct.
std::uint64_t PackRangeKey(std::uint32_t book, std::int32_t itab_first, std::int32_t itab_last) {
  constexpr std::uint64_t kMask = (std::uint64_t{1} << 20) - 1U;
  return (static_cast<std::uint64_t>(book) << 40) |
         ((static_cast<std::uint64_t>(static_cast<std::uint32_t>(itab_first)) & kMask) << 20) |
         (static_cast<std::uint64_t>(static_cast<std::uint32_t>(itab_last)) & kMask);
}

/// Appends the XTI `(book, itab_first, itab_last)` to `ranges` unless
/// already present in `seen`.
void AddXti(std::uint32_t book, std::int32_t itab_first, std::int32_t itab_last, SheetRangeTable& ranges,
            std::unordered_set<std::uint64_t>& seen) {
  if (seen.insert(PackRangeKey(book, itab_first, itab_last)).second) {
    ranges.xti.push_back(XtiEntry{book, itab_first, itab_last});
  }
}

/// Recursion helper for `collect_ptg_sheet_ranges`: when both sheet indices
/// resolved, appends their span in `book`.
void AddSheetRange(std::uint32_t book, std::int32_t itab_first, std::int32_t itab_last, SheetRangeTable& ranges,
                   std::unordered_set<std::uint64_t>& seen) {
  if (itab_first < 0 || itab_last < 0) {
    return;  // Unresolvable sheet name; the encode fails later with a precise error.
  }
  AddXti(book, itab_first, itab_last, ranges, seen);
}

/// The XTI a cross-workbook reference resolves through, plus any name its
/// link's cache lacks.
void AddExternalRef(const parser::AstNode& node, SheetRangeTable& ranges, std::unordered_set<std::uint64_t>& seen) {
  const std::uint32_t position = external_link_position(ranges, node);
  if (position == 0U) {
    return;  // The encode reports the unknown book.
  }
  XlsbLinkTables& link = ranges.links[position - 1U];
  if (node.kind() == parser::NodeKind::ExternalRef && !node.as_external_ref_structured().empty()) {
    // A table resolves through the link's file-stem sheet, appended last when the link lacks it; an unencodable one
    // gets no XTI, and the encode reports it.
    if (!external_ptg_list_encodable(node)) {
      return;
    }
    if (link.table_itab < 0 && !link.table_stem.empty()) {
      link.sheet_names.push_back(link.table_stem);
      link.table_itab = static_cast<int>(link.sheet_names.size()) - 1;
    }
    if (link.table_itab >= 0) {
      AddXti(position, link.table_itab, link.table_itab, ranges, seen);
    }
    return;
  }
  const std::string_view name = node.as_external_ref_name();
  if (!name.empty()) {
    // Saved book-scope whatever its sheet: the part records no name scope.
    if (external_name_ilbl(link, name) == 0U) {
      link.names.emplace_back(name);
    }
    AddXti(position, kXtiNoSheet, kXtiNoSheet, ranges, seen);
    return;
  }
  const int first = external_sheet_index(link, node.as_external_ref_sheet());
  const std::string_view sheet_end = node.as_external_ref_sheet_end();
  const int last = sheet_end.empty() ? first : external_sheet_index(link, sheet_end);
  AddSheetRange(position, first, last, ranges, seen);
}

enum class NameCollectMode : std::uint8_t { kPtg, kScopeResolved, kSheetQualified };

/// True for a cell-shaped name held as `_xlnm.<cell>`, which is the plain
/// `<cell>` record and never a parameter.
bool IsNameModePrefixed(std::string_view name) {
  return strings::case_insensitive_eq(parser::cell_shaped_name_prefix(name), parser::kNamePrefix);
}

/// The record name a reference spelled `name` resolves to.
std::string_view RecordName(std::string_view name) {
  return IsNameModePrefixed(name) ? parser::cell_shaped_name_bare(name) : name;
}

/// True when `name` matches an in-scope LET / LAMBDA parameter (`scope` holds
/// the parameters' bare names).
bool InParamScope(const std::vector<std::string_view>& scope, std::string_view name) {
  if (IsNameModePrefixed(name)) {
    return false;
  }
  name = parser::cell_shaped_name_bare(name);
  // Case-insensitive: see `Encoder::emit_name_ref`.
  return std::any_of(scope.begin(), scope.end(),
                     [name](std::string_view param) { return strings::case_insensitive_eq(param, name); });
}

/// Where a walk records each newly collected name's `fCalcExp` bit, and
/// whether the current node sits inside an argument of a PtgFuncVar 255 call.
struct MarkWalk {
  PlaceholderMarks* out;
  bool in_call;
};

/// Recursive worker for `collect_ptg_names` carrying the LET / LAMBDA
/// parameter names currently in scope (innermost last). A `NameRef`
/// matching an in-scope parameter resolves at encode time to that
/// parameter's hidden `_xlpm.<name>` placeholder (see
/// `Encoder::emit_name_ref`), so it must not be registered as an ordinary
/// workbook defined name. A callee with no function id (`Fn(3)`: a named
/// LAMBDA, or a name no one defined) is a name too. `mode` selects the view:
/// every unqualified name a `PtgName` or self-book `PtgNameX` needs
/// (`kPtg`); only names resolved from the formula's own scope
/// (`kScopeResolved`); or only sheet-qualified names, each added as `sheet`
/// NUL `name` (`kSheetQualified`).
void CollectNamesScoped(const parser::AstNode& node, std::vector<std::string>& names, NameSet& seen,
                        std::vector<std::string_view>& scope, NameCollectMode mode,
                        const std::vector<const parser::AstNode*>* values,
                        std::vector<std::string>* user_function_names, MarkWalk walk) {
  // Hidden `_xlfn.*` / `_xlpm.*` records and unqualified names.
  auto add = [&](std::string_view name, bool calc_exp) {
    if (mode != NameCollectMode::kSheetQualified) {
      if (AddName(name, names, seen) && walk.out != nullptr) {
        walk.out->bits.emplace(std::string(name), calc_exp);
      }
    }
  };
  const bool here = walk.in_call;
  const MarkWalk inner{walk.out, true};
  switch (node.kind()) {
    case parser::NodeKind::NameRef: {
      const std::string_view name = RecordName(node.as_name());
      if (!node.as_name_sheet().empty()) {
        // Resolves through a scoped key (a definition or its sheet's stub),
        // never a LET / LAMBDA parameter or a workbook placeholder.
        if (mode == NameCollectMode::kSheetQualified) {
          AddName(std::string(node.as_name_sheet()) + '\0' + std::string(name), names, seen);
        }
        return;
      }
      if (InParamScope(scope, node.as_name())) {
        return;  // LET / LAMBDA parameter: encoded via its _xlpm. placeholder.
      }
      if (values != nullptr && std::find(values->begin(), values->end(), &node) != values->end()) {
        add(function_value_storage_name(name), here);
        return;
      }
      add(name, here);
      return;
    }
    case parser::NodeKind::Call: {
      const std::string_view record_name = xlsb_user_function_record_name(node.as_call_name());
      const std::string_view name = record_name;
      const std::string_view addin_name = xlsb_addin_function_name(node.as_call_name());
      const bool udf_prefix_binds_parameter =
          strings::case_insensitive_starts_with(node.as_call_name(), parser::kUdfPrefix) &&
          InParamScope(scope, record_name);
      if (!addin_name.empty()) {
        // An `_xll.` callee resolves through the add-in book, not BrtName.
      } else if (UsesHiddenNameRoute(name) || DeclaresHiddenNameOnly(name)) {
        add(xlsb_hidden_function_name(name), here);
      } else if (udf_storage_call_is_known(node.as_call_name())) {
        add(node.as_call_name(), here);
      } else if (parser::lookup_func_by_name(name) == nullptr &&
                 (!InParamScope(scope, node.as_call_name()) || udf_prefix_binds_parameter)) {
        if (mode == NameCollectMode::kPtg) {
          if (udf_prefix_binds_parameter) {
            add(node.as_call_name(), here);
          }
          // The workbook collector tells a bare definition from an unknown `_xludf.` call.
          add_wide_name(node.as_call_name(), *user_function_names);
        }
      }
      // Arguments of a call stored through PtgFuncVar 255 (hidden-route, add-in, UDF or name) create placeholders
      // with fCalcExp set; built-ins such as SUM, and IFERROR's declaration-only route, do not.
      const bool user_call = !addin_name.empty() || UsesHiddenNameRoute(name) ||
                             udf_storage_call_is_known(node.as_call_name()) ||
                             parser::lookup_func_by_name(name) == nullptr;
      const MarkWalk arg_walk = user_call ? inner : walk;
      const std::uint32_t arity = node.as_call_arity();
      for (std::uint32_t i = 0; i < arity; ++i) {
        CollectNamesScoped(node.as_call_arg(i), names, seen, scope, mode, values, user_function_names, arg_walk);
      }
      return;
    }
    case parser::NodeKind::UnaryOp:
      CollectNamesScoped(node.as_unary_operand(), names, seen, scope, mode, values, user_function_names, walk);
      return;
    case parser::NodeKind::BinaryOp:
      for (std::uint32_t i = 0; i < node.as_binary_arity(); ++i) {
        CollectNamesScoped(node.as_binary_operand(i), names, seen, scope, mode, values, user_function_names, walk);
      }
      return;
    case parser::NodeKind::RangeOp:
      for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
        CollectNamesScoped(node.as_range_operand(i), names, seen, scope, mode, values, user_function_names, walk);
      }
      return;
    case parser::NodeKind::IntersectOp:
      CollectNamesScoped(node.as_intersect_lhs(), names, seen, scope, mode, values, user_function_names, walk);
      CollectNamesScoped(node.as_intersect_rhs(), names, seen, scope, mode, values, user_function_names, walk);
      return;
    case parser::NodeKind::UnionOp: {
      const std::uint32_t arity = node.as_union_arity();
      for (std::uint32_t i = 0; i < arity; ++i) {
        CollectNamesScoped(node.as_union_child(i), names, seen, scope, mode, values, user_function_names, walk);
      }
      return;
    }
    case parser::NodeKind::ImplicitIntersection:
      // Excel declares SINGLE for a legacy formula's implied `@` too, though the encoder drops that `@`.
      // SINGLE's own bit follows its operand, not the enclosing call.
      if (const std::string single = xlsb_hidden_function_name("SINGLE");
          walk.out != nullptr && walk.out->single_operand_sets && AddName(single, names, seen)) {
        walk.out->bits.emplace(single, walk.out->single_operand_sets(node.as_implicit_intersection_operand()));
      } else {
        add(single, here);
      }
      CollectNamesScoped(node.as_implicit_intersection_operand(), names, seen, scope, mode, values, user_function_names,
                         walk);
      return;
    case parser::NodeKind::ArrayLiteral: {
      const std::uint32_t rows = node.as_array_rows();
      const std::uint32_t cols = node.as_array_cols();
      for (std::uint32_t r = 0; r < rows; ++r) {
        for (std::uint32_t c = 0; c < cols; ++c) {
          CollectNamesScoped(node.as_array_element(r, c), names, seen, scope, mode, values, user_function_names, walk);
        }
      }
      return;
    }
    case parser::NodeKind::SpillRef: {
      // Stored as a call to the hidden `_xlfn.ANCHORARRAY` name (see
      // `Encoder::emit_spill_ref`), so it needs the same BrtName
      // registration any other future-function callee gets.
      add(xlsb_hidden_function_name("ANCHORARRAY"), here);
      // The anchor is stored as the hidden call's argument.
      if (const parser::AstNode* anchor = node.as_spill_ref_anchor_expr(); anchor != nullptr) {
        CollectNamesScoped(*anchor, names, seen, scope, mode, values, user_function_names, inner);
      }
      return;
    }
    case parser::NodeKind::ExternalRef:
      // `[0]!Rate` is never a LET / LAMBDA parameter and, like `Sheet2!Rate`,
      // not resolved from the formula's own scope.
      if (parser::is_self_book_name_ref(node) && mode == NameCollectMode::kPtg) {
        AddName(node.as_external_ref_name(), names, seen);
      }
      return;
    case parser::NodeKind::LambdaCall: {
      CollectNamesScoped(node.as_lambda_call_callee(), names, seen, scope, mode, values, user_function_names, walk);
      const std::uint32_t arity = node.as_lambda_call_arity();
      for (std::uint32_t i = 0; i < arity; ++i) {
        CollectNamesScoped(node.as_lambda_call_arg(i), names, seen, scope, mode, values, user_function_names, inner);
      }
      return;
    }
    case parser::NodeKind::LetBinding: {
      add(std::string(parser::kFnPrefix) + "LET", here);
      const std::uint32_t n = node.as_let_binding_count();
      const std::size_t scope_base = scope.size();
      for (std::uint32_t i = 0; i < n; ++i) {
        const std::string_view bare = parser::cell_shaped_name_bare(node.as_let_binding_name(i));
        add(std::string(parser::kParamPrefix) + std::string(parser::param_name_unprefixed(bare)), true);
        // Excel LET binds sequentially: a value expression sees only the
        // earlier bindings, so collect it before pushing this parameter.
        CollectNamesScoped(node.as_let_binding_expr(i), names, seen, scope, mode, values, user_function_names, inner);
        scope.push_back(bare);
      }
      CollectNamesScoped(node.as_let_body(), names, seen, scope, mode, values, user_function_names, inner);
      scope.resize(scope_base);
      return;
    }
    case parser::NodeKind::Lambda: {
      add(std::string(parser::kFnPrefix) + "LAMBDA", here);
      const std::uint32_t n = node.as_lambda_param_count();
      const std::uint32_t first_optional = n - node.as_lambda_optional_count();
      const std::size_t scope_base = scope.size();
      for (std::uint32_t i = 0; i < n; ++i) {
        const std::string_view bare = parser::cell_shaped_name_bare(node.as_lambda_param(i));
        // An optional parameter is declared through `_xlop.<name>`; its uses still go through `_xlpm.<name>`.
        if (i >= first_optional) {
          add(std::string(parser::kOptionalParamPrefix) + std::string(parser::param_name_unprefixed(bare)), true);
        }
        add(std::string(parser::kParamPrefix) + std::string(parser::param_name_unprefixed(bare)), true);
        scope.push_back(bare);
      }
      CollectNamesScoped(node.as_lambda_body(), names, seen, scope, mode, values, user_function_names, inner);
      scope.resize(scope_base);
      return;
    }
    // Leaves, and forms the encoder does not lower (StructuredRef): nothing
    // to collect. A future writer bundle that lowers these would extend
    // this switch alongside the corresponding `emit_*` case.
    default:
      return;
  }
}

}  // namespace

void add_wide_name(std::string_view name, std::vector<std::string>& names) {
  if (std::none_of(names.begin(), names.end(),
                   [name](const std::string& existing) { return sheet_names::wide_equal(existing, name); })) {
    names.emplace_back(name);
  }
}

bool udf_storage_call_is_known(std::string_view name) {
  if (!strings::case_insensitive_starts_with(name, parser::kUdfPrefix)) {
    return false;
  }
  const std::string_view bare = name.substr(parser::kUdfPrefix.size());
  return parser::lookup_func_by_name(bare) != nullptr || UsesHiddenNameRoute(bare);
}

std::string_view xlsb_addin_function_name(std::string_view name) {
  if (name.size() > parser::kXllPrefix.size() && strings::case_insensitive_starts_with(name, parser::kXllPrefix)) {
    return name.substr(parser::kXllPrefix.size());
  }
  return {};
}

std::string_view xlsb_user_function_record_name(std::string_view name) {
  if (strings::case_insensitive_starts_with(name, parser::kUdfPrefix) && !udf_storage_call_is_known(name)) {
    const std::string_view bare = name.substr(parser::kUdfPrefix.size());
    return bare;
  }
  return RecordName(name);
}

std::string sheet_scoped_name_key(std::int32_t itab, std::string_view name) {
  std::string key = std::to_string(itab);
  key.push_back('!');
  key.append(name);
  return key;
}

void collect_ptg_names(const parser::AstNode& node, std::vector<std::string>& names, NameSet& seen,
                       const std::vector<const parser::AstNode*>* function_values,
                       std::vector<std::string>& user_function_names, PlaceholderMarks& marks) {
  std::vector<std::string_view> scope;
  CollectNamesScoped(node, names, seen, scope, NameCollectMode::kPtg, function_values, &user_function_names,
                     MarkWalk{&marks, false});
}

void collect_scope_resolved_names(const parser::AstNode& node, std::vector<std::string>& names, NameSet& seen) {
  std::vector<std::string_view> scope;
  CollectNamesScoped(node, names, seen, scope, NameCollectMode::kScopeResolved, nullptr, nullptr,
                     MarkWalk{nullptr, false});
}

void collect_sheet_qualified_names(const parser::AstNode& node,
                                   std::vector<std::pair<std::string, std::string>>& qualified) {
  std::vector<std::string> keys;
  NameSet seen;
  std::vector<std::string_view> scope;
  CollectNamesScoped(node, keys, seen, scope, NameCollectMode::kSheetQualified, nullptr, nullptr,
                     MarkWalk{nullptr, false});
  for (const std::string& key : keys) {
    const std::size_t split = key.find('\0');
    qualified.emplace_back(key.substr(0, split), key.substr(split + 1));
  }
}

namespace {

// 1-based position in `table.links` of the link with `index`; 0 for none.
std::uint32_t LinkPositionOfIndex(const SheetRangeTable& table, std::uint32_t index) {
  for (std::size_t i = 0; index != 0U && i < table.links.size(); ++i) {
    if (table.links[i].index == index) {
      return static_cast<std::uint32_t>(i + 1U);
    }
  }
  return 0U;
}

}  // namespace

std::optional<std::pair<std::size_t, std::size_t>> SheetRangeTable::find_addin_name(std::string_view name) const {
  for (const auto fold : {sheet_names::Fold::kExact, sheet_names::Fold::kNarrow, sheet_names::Fold::kWide}) {
    for (std::size_t book = 0; book < addin_books.size(); ++book) {
      const auto& names = addin_books[book];
      const auto found = std::find_if(names.begin(), names.end(),
                                      [name, fold](const auto& n) { return sheet_names::same(n, name, fold); });
      if (found != names.end()) {
        return std::pair{book, static_cast<std::size_t>(found - names.begin())};
      }
    }
  }
  return std::nullopt;
}

std::uint32_t external_link_position(const SheetRangeTable& table, const parser::AstNode& node) {
  return external_link_position(table, node.as_external_ref_path(), node.as_external_ref_book());
}

std::uint32_t external_link_position(const SheetRangeTable& table, std::string_view path, std::string_view book) {
  if (table.indexer.index == nullptr) {
    return 0U;
  }
  return LinkPositionOfIndex(table, table.indexer.index(table.indexer.ctx, path, book));
}

int external_sheet_index(const XlsbLinkTables& link, std::string_view sheet) {
  return resolve_ixti(link.sheet_names, sheet);
}

std::uint32_t external_name_ilbl(const XlsbLinkTables& link, std::string_view name) {
  const std::size_t index = sheet_names::resolve(link.names, name);
  return index == sheet_names::kNotFound ? 0U : static_cast<std::uint32_t>(index + 1U);
}

void collect_ptg_sheet_ranges(const parser::AstNode& node, const std::vector<std::string>& sheet_names,
                              SheetRangeTable& ranges, std::unordered_set<std::uint64_t>& seen, std::int32_t own_itab) {
  switch (node.kind()) {
    case parser::NodeKind::Ref: {
      const parser::Reference& r = node.as_ref();
      if (!r.sheet.empty()) {
        const int itab = resolve_ixti(sheet_names, r.sheet);
        AddSheetRange(0U, itab, itab, ranges, seen);
      } else if (own_itab >= 0) {
        AddSheetRange(0U, own_itab, own_itab, ranges, seen);
      }
      return;
    }
    case parser::NodeKind::Ref3D: {
      const int itab_begin = resolve_ixti(sheet_names, node.as_ref3d_sheet_begin());
      const int itab_end = resolve_ixti(sheet_names, node.as_ref3d_sheet_end());
      AddSheetRange(0U, itab_begin, itab_end, ranges, seen);
      return;
    }
    case parser::NodeKind::ErrorLiteral: {
      // A sited `#REF!` is stored through its sheet's XTI, or the deleted-sheet one.
      const parser::RefErrorSite* site = node.as_ref_error_site();
      if (site == nullptr) {
        return;
      }
      if (site->form == parser::RefErrorSite::Form::kDeadSheet) {
        AddXti(0U, kXtiDeletedSheet, kXtiDeletedSheet, ranges, seen);
        return;
      }
      if (site->form == parser::RefErrorSite::Form::kExternal) {
        // Through its link's sheets, as a cell of that book is.
        if (const std::uint32_t position = external_link_position(ranges, site->path, site->book); position != 0U) {
          const XlsbLinkTables& link = ranges.links[position - 1U];
          const int first = external_sheet_index(link, site->sheet);
          AddSheetRange(position, first, site->sheet_end.empty() ? first : external_sheet_index(link, site->sheet_end),
                        ranges, seen);
        }
        return;
      }
      const int itab = resolve_ixti(sheet_names, site->sheet);
      AddSheetRange(0U, itab, itab, ranges, seen);
      return;
    }
    case parser::NodeKind::SpillRef:
      if (const parser::AstNode* anchor = node.as_spill_ref_anchor_expr(); anchor != nullptr) {
        collect_ptg_sheet_ranges(*anchor, sheet_names, ranges, seen, own_itab);
      } else if (const parser::Reference& r = node.as_spill_ref(); !r.sheet.empty()) {
        const int itab = resolve_ixti(sheet_names, r.sheet);
        AddSheetRange(0U, itab, itab, ranges, seen);
      } else if (own_itab >= 0) {
        AddSheetRange(0U, own_itab, own_itab, ranges, seen);
      }
      return;
    case parser::NodeKind::StructuredRef: {
      // PtgList names its table's sheet through an XTI.
      if (const std::optional<std::int32_t> itab = structured_ref_sheet(node, ranges)) {
        AddSheetRange(0U, *itab, *itab, ranges, seen);
      }
      return;
    }
    case parser::NodeKind::NameRef:
    case parser::NodeKind::ExternalRef: {
      if (node.kind() == parser::NodeKind::ExternalRef && !parser::is_self_book_name_ref(node)) {
        AddExternalRef(node, ranges, seen);
        return;
      }
      // `Sheet1!Rate` and `[0]!Rate` encode as `PtgNameX` through the
      // book-scope entry.
      if (node.kind() == parser::NodeKind::ExternalRef || !node.as_name_sheet().empty()) {
        AddXti(0U, kXtiNoSheet, kXtiNoSheet, ranges, seen);
      }
      return;
    }
    case parser::NodeKind::LambdaCall: {
      collect_ptg_sheet_ranges(node.as_lambda_call_callee(), sheet_names, ranges, seen, own_itab);
      const std::uint32_t arity = node.as_lambda_call_arity();
      for (std::uint32_t i = 0; i < arity; ++i) {
        collect_ptg_sheet_ranges(node.as_lambda_call_arg(i), sheet_names, ranges, seen, own_itab);
      }
      return;
    }
    case parser::NodeKind::Call: {
      if (const std::string_view addin_name = xlsb_addin_function_name(node.as_call_name()); !addin_name.empty()) {
        if (ranges.addin_books.empty()) {
          ranges.addin_books.emplace_back();
        }
        add_wide_name(addin_name, ranges.addin_books.front());
      }
      const std::uint32_t arity = node.as_call_arity();
      for (std::uint32_t i = 0; i < arity; ++i) {
        collect_ptg_sheet_ranges(node.as_call_arg(i), sheet_names, ranges, seen, own_itab);
      }
      return;
    }
    case parser::NodeKind::UnaryOp:
      collect_ptg_sheet_ranges(node.as_unary_operand(), sheet_names, ranges, seen, own_itab);
      return;
    case parser::NodeKind::BinaryOp:
      for (std::uint32_t i = 0; i < node.as_binary_arity(); ++i) {
        collect_ptg_sheet_ranges(node.as_binary_operand(i), sheet_names, ranges, seen, own_itab);
      }
      return;
    case parser::NodeKind::RangeOp:
      for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
        collect_ptg_sheet_ranges(node.as_range_operand(i), sheet_names, ranges, seen, own_itab);
      }
      return;
    case parser::NodeKind::IntersectOp:
      collect_ptg_sheet_ranges(node.as_intersect_lhs(), sheet_names, ranges, seen, own_itab);
      collect_ptg_sheet_ranges(node.as_intersect_rhs(), sheet_names, ranges, seen, own_itab);
      return;
    case parser::NodeKind::UnionOp: {
      const std::uint32_t arity = node.as_union_arity();
      for (std::uint32_t i = 0; i < arity; ++i) {
        collect_ptg_sheet_ranges(node.as_union_child(i), sheet_names, ranges, seen, own_itab);
      }
      return;
    }
    case parser::NodeKind::ImplicitIntersection:
      collect_ptg_sheet_ranges(node.as_implicit_intersection_operand(), sheet_names, ranges, seen, own_itab);
      return;
    case parser::NodeKind::ArrayLiteral: {
      const std::uint32_t rows = node.as_array_rows();
      const std::uint32_t cols = node.as_array_cols();
      for (std::uint32_t r = 0; r < rows; ++r) {
        for (std::uint32_t c = 0; c < cols; ++c) {
          collect_ptg_sheet_ranges(node.as_array_element(r, c), sheet_names, ranges, seen, own_itab);
        }
      }
      return;
    }
    case parser::NodeKind::LetBinding: {
      const std::uint32_t n = node.as_let_binding_count();
      for (std::uint32_t i = 0; i < n; ++i) {
        collect_ptg_sheet_ranges(node.as_let_binding_expr(i), sheet_names, ranges, seen, own_itab);
      }
      collect_ptg_sheet_ranges(node.as_let_body(), sheet_names, ranges, seen, own_itab);
      return;
    }
    case parser::NodeKind::Lambda:
      collect_ptg_sheet_ranges(node.as_lambda_body(), sheet_names, ranges, seen, own_itab);
      return;
    default:
      return;
  }
}

void collect_own_sheet_range(std::int32_t itab, SheetRangeTable& ranges, std::unordered_set<std::uint64_t>& seen) {
  AddSheetRange(0U, itab, itab, ranges, seen);
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
