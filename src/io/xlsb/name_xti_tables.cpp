//
// The `BrtName` and `BrtExternSheet` tables of an `.xlsb` save, collected over one walk of the workbook's
// formulas. Declared in `io/xlsb/workbook_bin_writer.h`.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "external_book.h"
#include "external_link.h"
#include "io/dynamic_array_formula.h"
#include "io/external_link_use.h"
#include "io/ooxml_defs.h"
#include "io/sheet_formula_sites.h"
#include "io/xlsb/external_link_writer.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/pivot_part_plan.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/table_records.h"
#include "io/xlsb/workbook_bin_writer.h"
#include "io/xlsb/workbook_bin_writer_internal.h"
#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "parser/parser.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {

using detail::RecordNameText;

// ---------------------------------------------------------------------------
// PtgName table (BrtName): defined names + future-function callees
// ---------------------------------------------------------------------------

namespace {

/// The scopes each defined-name spelling is declared in, compared like defined names.
using DefinedScopes = std::unordered_map<std::string, std::vector<std::int32_t>, NameKeyHash, NameKeyEqual>;

struct UserFunctionCandidate {
  std::string name;
  std::int32_t scope_sheet_id = -1;
};

void SortNamesByFold(std::vector<std::string>& names) {
  if (names.size() < 2U) {
    return;
  }
  std::vector<std::string> folds;
  folds.reserve(names.size());
  for (const std::string& name : names) {
    folds.push_back(sheet_names::wide_key(name).value_or(name));
  }
  std::vector<std::uint32_t> order;
  sorted_index_order_ascending(order, folds);
  apply_index_order(names, order);
}

/// Whether exactly one key of `keys` equals `key` under the wide fold, so a
/// spelling the case-fold key misses still resolves through it.
bool HasUniqueWideKey(const NameSet& keys, std::string_view key) {
  std::size_t count = 0;
  for (const std::string& existing : keys) {
    if (sheet_names::wide_equal(existing, key) && ++count > 1U) {
      return false;
    }
  }
  return count == 1U;
}

/// Whether a definition scoped to one of `scopes` is visible from `sheet_id`.
bool VisibleFrom(const std::vector<std::int32_t>& scopes, std::int32_t sheet_id) {
  return std::any_of(scopes.begin(), scopes.end(), [sheet_id](std::int32_t s) { return s < 0 || s == sheet_id; });
}

/// `tree` when given, else `formula` parsed into `arena`; null when it does not parse cleanly.
const parser::AstNode* ParseOrNull(std::string_view formula, Arena& arena, parser::ParserOptions opts,
                                   const parser::AstNode* tree) {
  if (tree != nullptr) {
    return tree;
  }
  parser::Parser p(formula, arena, opts);
  const parser::AstNode* root = p.parse();
  return p.errors().empty() ? root : nullptr;
}

/// Parses `formula` (with or without a leading `=`) and folds every name
/// `collect_ptg_names` finds into `names` / `seen`. Parse failures are
/// silently skipped here — `EncodeCellFormula` / the defined-name
/// encode pass below surface the same failure as a proper `Expected`
/// error when the formula is actually encoded.
///
/// `scope_sheet_id` is the scope the formula resolves names from (see
/// `BuildNameTableForScope`). Every referenced text defined only as the
/// local name of sheets other than that scope is added to `invisible`:
/// Excel resolves such a reference to `#NAME?`, so it needs a
/// workbook-scope record of its own rather than an ordinal borrowed from
/// another sheet's definition, which would read back as that sheet's
/// qualified name. Every sheet-qualified reference is appended to
/// `qualified` as `(sheet, name)`.
void CollectNamesFromFormula(std::string_view formula, std::int32_t scope_sheet_id, const DefinedScopes& defined_scopes,
                             std::vector<std::string>& names, NameSet& seen, std::vector<std::string>& invisible,
                             NameSet& invisible_seen, std::vector<std::pair<std::string, std::string>>& qualified,
                             parser::ParserOptions opts, std::vector<UserFunctionCandidate>& user_function_names,
                             PlaceholderMarks& marks, const parser::AstNode* tree = nullptr) {
  formula = strip_formula_prefix(formula);
  Arena arena;
  const parser::AstNode* root = ParseOrNull(formula, arena, opts, tree);
  if (root == nullptr) {
    return;
  }
  // The visibility rule `name_shapes` applies when the cell is encoded.
  const NameShapes visible_names = [&](const parser::AstNode& node) {
    NameShape shape;
    if (node.kind() != parser::NodeKind::NameRef) {
      return shape;
    }
    const auto it = find_name_key(defined_scopes, node.as_name());
    if (it != defined_scopes.end() && VisibleFrom(it->second, scope_sheet_id)) {
      shape.defined = true;
    }
    return shape;
  };
  const std::vector<const parser::AstNode*> function_values = function_value_refs(*root, visible_names);
  std::vector<std::string> formula_user_function_names;
  collect_ptg_names(*root, names, seen, &function_values, formula_user_function_names, marks);
  for (std::string& name : formula_user_function_names) {
    user_function_names.push_back(UserFunctionCandidate{std::move(name), scope_sheet_id});
  }
  collect_sheet_qualified_names(*root, qualified);
  std::vector<std::string> referenced;
  NameSet referenced_seen;
  collect_scope_resolved_names(*root, referenced, referenced_seen);
  for (std::string& text : referenced) {
    const auto it = find_name_key(defined_scopes, text);
    if (it == defined_scopes.end()) {
      continue;
    }
    if (!VisibleFrom(it->second, scope_sheet_id) && invisible_seen.insert(text).second) {
      invisible.push_back(std::move(text));
    }
  }
}

}  // namespace

namespace {

/// Walks every sheet's formulas once, handing each visit to every collector in turn.
template <typename... Collectors>
void WalkSheetFormulas(const Workbook& wb, Collectors&... collectors) {
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    (collectors.begin_sheet(i), ...);
    ForEachSheetFormula(wb.sheet(i), [&](std::string_view formula, SheetFormulaSite site, const parser::AstNode* tree) {
      (collectors.visit(formula, site, tree), ...);
    });
  }
}

/// The `BrtName` slots of a save: defined names on construction, then each sheet formula, then the table formulas,
/// the calculated formulas of the pivot caches and the ordering in `finish`.
struct NameCollector {
  explicit NameCollector(const Workbook& book);
  void begin_sheet(std::size_t sheet_index);
  void visit(std::string_view formula, SheetFormulaSite site, const parser::AstNode* tree);
  void finish(std::vector<OrderedName>& ordered_names);
  /// Points SINGLE's operand test at the names visible from `scope` (`-1`: the workbook).
  void set_scope(std::int32_t scope);

  const Workbook& wb;
  NameShapePass shape_pass;
  PlaceholderMarks marks;
  std::vector<std::string> names;
  NameSet seen;
  std::vector<UserFunctionCandidate> user_function_names;
  std::vector<UserFunctionCandidate> cell_user_function_names;
  std::vector<std::string> invisible;
  NameSet invisible_seen;
  std::vector<std::pair<std::string, std::string>> qualified;
  DefinedScopes defined_scopes;
  NameSet scoped_keys;
  std::int32_t sheet_scope = -1;
};

NameCollector::NameCollector(const Workbook& book) : wb(book), shape_pass(book) {
  for (const DefinedName& dn : wb.defined_names()) {
    names.push_back(dn.name);
    seen.insert(dn.name);
    defined_scopes[dn.name].push_back(dn.local_sheet_id);
    scoped_keys.insert(sheet_scoped_name_key(dn.local_sheet_id, dn.name));
  }
  for (const DefinedName& dn : wb.defined_names()) {
    set_scope(dn.local_sheet_id);
    CollectNamesFromFormula(dn.formula, dn.local_sheet_id, defined_scopes, names, seen, invisible, invisible_seen,
                            qualified, parser::name_body_options(), user_function_names, marks);
  }
}

void NameCollector::set_scope(std::int32_t scope) {
  const std::size_t sheet_index = scope < 0 ? wb.sheet_count() : static_cast<std::size_t>(scope);
  marks.single_operand_sets = [shapes = shape_pass.for_sheet(sheet_index)](const parser::AstNode& operand) {
    return name_sets_calc_exp(operand, shapes);
  };
}

void NameCollector::begin_sheet(std::size_t sheet_index) {
  sheet_scope = static_cast<std::int32_t>(sheet_index);
  set_scope(sheet_scope);
}

void NameCollector::visit(std::string_view formula, SheetFormulaSite site, const parser::AstNode* tree) {
  if (site == SheetFormulaSite::kOwnRange) {
    return;
  }
  std::vector<UserFunctionCandidate>& formula_user_function_names =
      site == SheetFormulaSite::kCell || site == SheetFormulaSite::kLegacyCell ? cell_user_function_names
                                                                               : user_function_names;
  CollectNamesFromFormula(formula, sheet_scope, defined_scopes, names, seen, invisible, invisible_seen, qualified, {},
                          formula_user_function_names, marks, tree);
}

void NameCollector::finish(std::vector<OrderedName>& ordered_names) {
  ForEachWrittenTableFormula(wb, [&](std::string_view formula, std::size_t sheet_index) {
    set_scope(static_cast<std::int32_t>(sheet_index));
    CollectNamesFromFormula(formula, static_cast<std::int32_t>(sheet_index), defined_scopes, names, seen, invisible,
                            invisible_seen, qualified, {}, user_function_names, marks);
  });
  collect_pivot_formula_names(wb, names, seen, marks);
  // Cell spellings come first; each candidate keeps its scope for the visibility test.
  const std::size_t defined_count = wb.defined_names().size();
  std::vector<std::string> user_function_stubs;
  // Any wide match counts, ambiguous included: each could capture a bare stub on load.
  const auto has_definition = [this](std::string_view name) {
    return find_name_key(defined_scopes, name) != defined_scopes.end() ||
           std::any_of(defined_scopes.begin(), defined_scopes.end(),
                       [name](const auto& entry) { return sheet_names::wide_equal(entry.first, name); });
  };
  const auto collect_user_stub = [&](const UserFunctionCandidate& candidate) {
    const std::string_view raw_name = candidate.name;
    if (!xlsb_addin_function_name(raw_name).empty()) {
      return;
    }
    const std::string_view normalized_name = xlsb_user_function_record_name(raw_name);
    const bool has_udf_prefix = strings::case_insensitive_starts_with(raw_name, parser::kUdfPrefix);
    const auto raw_definition = find_name_key(defined_scopes, raw_name);
    const auto bare_definition = find_name_key(defined_scopes, normalized_name);
    std::string_view record_name = normalized_name;
    const bool raw_name_seen = seen.count(std::string(raw_name)) != 0U;
    if (has_udf_prefix && (raw_name_seen || has_definition(raw_name))) {
      record_name = raw_name;
    } else if (has_udf_prefix && normalized_name != raw_name && has_definition(normalized_name)) {
      // A prefixed stub keeps a bare defined name from capturing the `_xludf.` call on load.
      record_name = raw_name;
    }

    if (has_udf_prefix && record_name == raw_name && raw_definition != defined_scopes.end() &&
        VisibleFrom(raw_definition->second, candidate.scope_sheet_id)) {
      return;
    }
    if (!has_udf_prefix && bare_definition != defined_scopes.end() &&
        VisibleFrom(bare_definition->second, candidate.scope_sheet_id)) {
      return;
    }
    add_wide_name(record_name, user_function_stubs);
  };
  for (const UserFunctionCandidate& candidate : cell_user_function_names) {
    collect_user_stub(candidate);
  }
  for (const UserFunctionCandidate& candidate : user_function_names) {
    collect_user_stub(candidate);
  }

  // Placeholders in a stub's fold class are represented by the stub alone.
  const auto is_user_function_stub = [&user_function_stubs](std::string_view name) {
    return std::any_of(user_function_stubs.begin(), user_function_stubs.end(),
                       [name](const std::string& stub) { return sheet_names::wide_equal(stub, name); });
  };
  const std::size_t first_placeholder = std::min(defined_count, names.size());
  names.erase(std::remove_if(names.begin() + static_cast<std::ptrdiff_t>(first_placeholder), names.end(),
                             [&](const std::string& name) { return is_user_function_stub(name); }),
              names.end());
  invisible.erase(std::remove_if(invisible.begin(), invisible.end(),
                                 [&](const std::string& name) { return is_user_function_stub(name); }),
                  invisible.end());

  // A referenced spelling that resolves to a defined name only under the wide
  // fold reaches that record; a placeholder stays for genuinely unresolved text.
  for (std::size_t i = 0; i < names.size(); ++i) {
    if (i >= defined_count && find_wide_name_key(defined_scopes, names[i]) != defined_scopes.end()) {
      continue;
    }
    if (i < defined_count) {
      ordered_names.push_back(
          OrderedName{std::move(names[i]), wb.defined_names()[i].local_sheet_id, false, i, std::nullopt});
    } else {
      ordered_names.push_back(OrderedName{std::move(names[i]), -1, false, std::nullopt, std::nullopt});
    }
  }
  for (std::string& text : invisible) {
    ordered_names.push_back(OrderedName{std::move(text), -1, false, std::nullopt, std::nullopt});
  }
  for (auto& [sheet, name] : qualified) {
    const std::size_t itab = wb.sheet_index_by_name(sheet);
    if (itab >= wb.sheet_count()) {
      continue;  // The encoder reports the unknown sheet.
    }
    const auto scope = static_cast<std::int32_t>(itab);
    // A stub stands only for a name that resolves neither locally nor in workbook scope, as the encoder looks it up.
    const std::string local_key = sheet_scoped_name_key(scope, name);
    const std::string book_key = sheet_scoped_name_key(-1, name);
    if (scoped_keys.count(local_key) == 0 && scoped_keys.count(book_key) == 0 &&
        (HasUniqueWideKey(scoped_keys, local_key) || HasUniqueWideKey(scoped_keys, book_key))) {
      continue;
    }
    if (scoped_keys.count(book_key) == 0 && scoped_keys.insert(local_key).second) {
      ordered_names.push_back(OrderedName{std::move(name), scope, false, std::nullopt, std::nullopt});
    }
  }
  SortNamesByFold(user_function_stubs);
  for (std::string& name : user_function_stubs) {
    if (!name.empty()) {
      ordered_names.push_back(OrderedName{std::move(name), -1, true, std::nullopt, std::nullopt});
    }
  }
  for (OrderedName& slot : ordered_names) {
    if (!slot.defined_index.has_value() && !slot.user_function_stub) {
      if (const auto mark = marks.bits.find(slot.name); mark != marks.bits.end()) {
        slot.calc_exp = mark->second;
      }
    }
  }
  std::vector<std::string> keys;
  std::vector<std::string> scope_keys;
  keys.reserve(ordered_names.size());
  scope_keys.reserve(ordered_names.size());
  // A scope naming no sheet is kept and written as stored; it sorts as a workbook-scope name.
  const auto book_scope = [&](std::int32_t itab) {
    return itab < 0 || static_cast<std::size_t>(itab) >= wb.sheet_count();
  };
  for (const OrderedName& slot : ordered_names) {
    keys.push_back(sheet_names::order_key(RecordNameText(slot.name), wb.excel_profile()));
    scope_keys.push_back(
        book_scope(slot.itab)
            ? std::string()
            : sheet_names::order_key(wb.sheet(static_cast<std::size_t>(slot.itab)).name(), wb.excel_profile()));
  }
  const auto slot_less = [&](std::uint32_t lhs, std::uint32_t rhs) {
    if (keys[lhs] != keys[rhs]) {
      return keys[lhs] < keys[rhs];
    }
    const bool lhs_book = book_scope(ordered_names[lhs].itab);
    if (lhs_book != book_scope(ordered_names[rhs].itab)) {
      return !lhs_book;
    }
    if (scope_keys[lhs] != scope_keys[rhs]) {
      return scope_keys[lhs] < scope_keys[rhs];
    }
    return ordered_names[lhs].itab < ordered_names[rhs].itab;
  };
  std::vector<std::uint32_t> order;
  sorted_index_order(order, static_cast<std::uint32_t>(ordered_names.size()), make_index_less(slot_less));
  apply_index_order(ordered_names, order);
}

}  // namespace

/// Builds the workbook's `BrtName` records: every genuine defined name
/// (`Workbook::defined_names()`), the hidden future-function / parameter
/// names and ordinary name references, a workbook-scope placeholder for each
/// name referenced where none of its definitions is visible, an empty stub
/// scoped to `S` for each `S!Name` that neither `S` nor the workbook defines,
/// and one ordinary stub per unknown function-name fold class. They are
/// ordered as Excel orders them (measured on Mac in two UI locales): by the
/// record text under the workbook profile's comparison collation, equal text
/// by scope, sheet-local names by sheet name and the workbook's last. A
/// Windows profile takes the same model under its own collation (unmeasured
/// on Windows). Slot `i` is the record a `PtgName` reaches with
/// `ilbl == i + 1`.
///
/// Unknown function names are collected from cell formulas first, so a
/// cell's spelling governs its fold class. A definition suppresses the stub
/// only where it is visible: a sheet-local one on its own sheet, while
/// another sheet calling the same name still gets the workbook stub. A
/// `NameRef` placeholder in a stub's fold class is the same unresolved
/// record, so it leaves the placeholder slots and only the stub remains.
///
/// Defined names take one slot each, duplicate name text included:
/// `Workbook::set_defined_name_scoped` deliberately admits a
/// workbook-scoped and a sheet-local name spelling the same text, and
/// each slot names its entry by `defined_index`.
void BuildOrderedNames(const Workbook& wb, std::vector<OrderedName>& ordered_names) {
  NameCollector names(wb);
  WalkSheetFormulas(wb, names);
  names.finish(ordered_names);
}

/// Builds the `name -> ilbl` map `encode_ptgs` consults for a formula
/// that lives in `scope_sheet_id` (a 0-based sheet index for a cell
/// formula or a sheet-local defined name, `-1` for a workbook-scoped
/// defined name).
///
/// A `PtgName` token carries no scope of its own — it is a bare ordinal
/// into the `BrtName` table — so the scope has to be resolved here, at
/// encode time, exactly as Excel resolves it when reading the file back:
/// a sheet-local name shadows a workbook-scoped one of the same text for
/// formulas on that sheet, and the workbook-scoped name is reached only
/// where no local one exists. Encoding a single workbook-wide ordinal
/// per name text would silently re-point one of the two.
///
/// The three passes are layered by precedence and rely on `emplace`
/// leaving an entry that is already present alone:
///   1. names local to `scope_sheet_id`, stubs included — these shadow
///      everything;
///   2. workbook-scoped names, filling any text no local one claimed;
///   3. every placeholder slot, then every remaining defined slot. The
///      placeholders are the hidden `_xlfn.*` / `_xlpm.*` names (which
///      have no scope), undefined names, and the workbook-scope record
///      `BuildOrderedNames` adds for a text that exists only as another
///      sheet's local name: that reference is `#NAME?` in Excel, and
///      reaching the other sheet's record instead would read back as
///      that sheet's qualified name.
NameTable BuildNameTableForScope(const Workbook& wb, const std::vector<OrderedName>& ordered_names,
                                 std::int32_t scope_sheet_id) {
  const std::vector<DefinedName>& defined = wb.defined_names();
  // The `ilbl` of each defined name's record, in definition order.
  std::vector<std::uint32_t> defined_ilbl(defined.size(), 0U);
  for (std::size_t i = 0; i < ordered_names.size(); ++i) {
    if (ordered_names[i].defined_index.has_value()) {
      defined_ilbl[*ordered_names[i].defined_index] = static_cast<std::uint32_t>(i + 1);
    }
  }
  NameTable name_table;
  name_table.reserve(ordered_names.size());
  if (scope_sheet_id >= 0) {
    for (std::size_t k = 0; k < defined.size(); ++k) {
      if (defined[k].local_sheet_id == scope_sheet_id) {
        name_table.emplace(defined[k].name, defined_ilbl[k]);
      }
    }
    // A stub scoped to this sheet is its local name too: Excel resolves a
    // bare `NOSUCH(1)` on Sheet1 to the stub `Sheet1!NOSUCH` created there.
    for (std::size_t i = 0; i < ordered_names.size(); ++i) {
      if (!ordered_names[i].defined_index.has_value() && ordered_names[i].itab == scope_sheet_id) {
        name_table.emplace(ordered_names[i].name, static_cast<std::uint32_t>(i + 1));
      }
    }
  }
  for (std::size_t k = 0; k < defined.size(); ++k) {
    if (defined[k].local_sheet_id < 0) {
      name_table.emplace(defined[k].name, defined_ilbl[k]);
    }
  }
  for (std::size_t i = 0; i < ordered_names.size(); ++i) {
    const OrderedName& slot = ordered_names[i];
    if (slot.defined_index.has_value()) {
      continue;
    }
    // A defined name visible here under the wide fold wins over a user-function stub.
    if (slot.user_function_stub && std::any_of(defined.begin(), defined.end(), [&](const DefinedName& dn) {
          return (dn.local_sheet_id < 0 || dn.local_sheet_id == scope_sheet_id) &&
                 sheet_names::wide_equal(dn.name, slot.name);
        })) {
      continue;
    }
    // A sheet-scoped stub is reachable only through its qualified key.
    name_table.emplace(slot.itab < 0 ? slot.name : sheet_scoped_name_key(slot.itab, slot.name),
                       static_cast<std::uint32_t>(i + 1));
  }
  for (std::size_t k = 0; k < defined.size(); ++k) {
    const auto resolved = find_name_key(name_table, defined[k].name);
    if (resolved != name_table.end() && resolved->second != 0U && resolved->second <= ordered_names.size() &&
        ordered_names[resolved->second - 1U].user_function_stub) {
      // A defined name's key never replaces the user-function stub chosen for this scope.
      continue;
    }
    name_table.emplace(defined[k].name, defined_ilbl[k]);
  }
  // Scope-independent keys for sheet-qualified references (`Sheet2!Local`).
  for (std::size_t k = 0; k < defined.size(); ++k) {
    name_table.emplace(sheet_scoped_name_key(defined[k].local_sheet_id, defined[k].name), defined_ilbl[k]);
  }
  return name_table;
}

NameTable BuildLaterFunctionTable(const std::vector<OrderedName>& ordered_names) {
  NameTable table;
  for (std::size_t i = 0; i < ordered_names.size(); ++i) {
    if (strings::case_insensitive_starts_with(ordered_names[i].name, parser::kFnPrefix)) {
      table.emplace(ordered_names[i].name, static_cast<std::uint32_t>(i + 1));
    }
  }
  return table;
}

// ---------------------------------------------------------------------------
// ExternSheet table (BrtExternSheet): every sheet-qualified reference's
// (itabFirst, itabLast) span, single- and multi-sheet alike.
// ---------------------------------------------------------------------------

namespace {

/// Parses `formula` (no leading `=`) and folds every distinct
/// `(itabFirst, itabLast)` span `collect_ptg_sheet_ranges` finds into
/// `ranges` / `seen`. Parse failures are silently skipped here --
/// `EncodeCellFormula` surfaces the same failure as a proper `Expected`
/// error when the formula is actually encoded.
void CollectSheetRangesFromFormula(std::string_view formula, const std::vector<std::string>& sheet_names,
                                   SheetRangeTable& ranges, std::unordered_set<std::uint64_t>& seen,
                                   std::int32_t own_itab = -1, parser::ParserOptions opts = {},
                                   const parser::AstNode* tree = nullptr) {
  Arena arena;
  const parser::AstNode* root = ParseOrNull(formula, arena, opts, tree);
  if (root == nullptr) {
    return;
  }
  collect_ptg_sheet_ranges(*root, sheet_names, ranges, seen, own_itab);
}

/// The XTI that names, among the saved `links`, what a retained entry of
/// another workbook named in the source; none when no link carries it.
std::optional<XtiEntry> ExternalSeedEntry(const XlsbExternSheetEntry& entry, const std::vector<XlsbLinkTables>& links) {
  for (std::size_t k = 0; k < links.size(); ++k) {
    if (links[k].index != entry.external_book) {
      continue;
    }
    const auto position = static_cast<std::uint32_t>(k + 1U);
    if (entry.first.empty() && entry.last.empty()) {
      return XtiEntry{position, kXtiNoSheet, kXtiNoSheet};
    }
    const int first = external_sheet_index(links[k], entry.first);
    const int last = external_sheet_index(links[k], entry.last);
    if (first < 0 || last < 0) {
      return std::nullopt;
    }
    return XtiEntry{position, first, last};
  }
  return std::nullopt;
}

/// The XTI of this workbook's sheets `first` to `last`; none when either names no sheet.
std::optional<XtiEntry> LocalSpanXti(const Workbook& wb, std::string_view first, std::string_view last) {
  const std::size_t first_itab = wb.sheet_index_by_name(first);
  const std::size_t last_itab = wb.sheet_index_by_name(last);
  if (first_itab >= wb.sheet_count() || last_itab >= wb.sheet_count()) {
    return std::nullopt;
  }
  return XtiEntry{0U, static_cast<std::int32_t>(first_itab), static_cast<std::int32_t>(last_itab)};
}

/// Appends `entry` to `entries` unless an equal one is there.
void AppendUnique(std::vector<XtiEntry>& entries, const XtiEntry& entry) {
  if (std::find(entries.begin(), entries.end(), entry) == entries.end()) {
    entries.push_back(entry);
  }
}

/// True when any record run of `tail` holds a future-record block.
bool TailHoldsFutureRecord(const XlsbSheetTail& tail) {
  for (const std::vector<std::uint8_t>* run :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    if (contains_record_type(*run, kFrtBegin)) {
      return true;
    }
  }
  return false;
}

/// True when `sheet` relates a table part kept verbatim, whose formulas hold source `ixti` values.
bool KeepsTablePart(const Sheet& sheet) {
  const std::vector<UnknownRelationship>& rels = sheet.unknown_relationships();
  return std::any_of(rels.begin(), rels.end(), [](const UnknownRelationship& rel) { return rel.type == kRelTable; });
}

/// The leading entries of the `BrtExternSheet` table: the source
/// workbook's table, in its `ixti` order, when a retained sheet tail holds
/// a block, or the sheet keeps a table part verbatim, that may reference it, so those verbatim indices keep naming
/// the same sheets. Another workbook's entry is re-pointed at its link's
/// position in `links`. Fails when an entry no longer names a sheet it can
/// be bound to (renamed or removed since load, or an unbound link), since
/// the retained bytes would then reference the wrong sheet; with only kept
/// table parts retained, such an entry names a deleted sheet instead, as a
/// formula naming a removed sheet does.
Expected<SheetRangeTable, Error> SeedFromRetainedTails(const Workbook& wb, const std::vector<XlsbLinkTables>& links) {
  SheetRangeTable seed;
  bool strict = false;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    strict =
        strict || (!wb.sheet(i).xlsb_tail().extern_sheets.empty() && TailHoldsFutureRecord(wb.sheet(i).xlsb_tail()));
  }
  const XtiEntry deleted{0U, kXtiDeletedSheet, kXtiDeletedSheet};
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    const XlsbSheetTail& tail = wb.sheet(i).xlsb_tail();
    if (tail.extern_sheets.empty() || !(TailHoldsFutureRecord(tail) || KeepsTablePart(wb.sheet(i)))) {
      continue;
    }
    std::unordered_map<const std::vector<std::string>*, std::uint32_t> addin_positions;
    for (const XlsbExternSheetEntry& entry : tail.extern_sheets) {
      if (entry.addin_names != nullptr) {
        // All source XTIs that name the same add-in share its name table.
        const auto [position, added] = addin_positions.try_emplace(
            entry.addin_names.get(), static_cast<std::uint32_t>(links.size() + seed.addin_books.size() + 1U));
        if (added) {
          seed.addin_books.push_back(*entry.addin_names);
        }
        seed.xti.push_back(XtiEntry{position->second, kXtiNoSheet, kXtiNoSheet});
        continue;
      }
      if (entry.external_book != 0U) {
        const std::optional<XtiEntry> xti = ExternalSeedEntry(entry, links);
        if (!xti && !strict) {
          seed.xti.push_back(deleted);
          continue;
        }
        if (!xti) {
          return make_error(FormulonErrorCode::kIoXlsbRetainedPartStale,
                            "retained XLSB sheet records reference an external sheet no link carries",
                            std::string(kWriteXlsbContext) + " sheet=" + wb.sheet(i).name() + " ref=" + entry.first);
        }
        seed.xti.push_back(*xti);
        continue;
      }
      if (entry.first.empty() && entry.last.empty() && !entry.unresolved) {
        seed.xti.push_back(XtiEntry{0U, kXtiNoSheet, kXtiNoSheet});
        continue;
      }
      const std::optional<XtiEntry> span = LocalSpanXti(wb, entry.first, entry.last);
      if (entry.deleted_sheet || (!strict && (entry.unresolved || !span))) {
        seed.xti.push_back(deleted);
        continue;
      }
      if (entry.unresolved || !span) {
        return make_error(FormulonErrorCode::kIoXlsbRetainedPartStale,
                          "retained XLSB sheet records reference a sheet this workbook no longer has",
                          std::string(kWriteXlsbContext) + " sheet=" + wb.sheet(i).name() + " ref=" + entry.first);
      }
      seed.xti.push_back(*span);
    }
    break;
  }
  return seed;
}

/// Sets the link sheet an external table reference names: the supporting file's decoded name without its extension,
/// already the last sheet entry or else to be appended (`XlsbLinkTables::table_stem`), as the only entry of a link
/// with none.
void SetExternalTableSheet(const ExternalLinkRecord& link, XlsbLinkTables& tables) {
  std::string stem = external_link_file_stem(link);
  if (stem.empty()) {
    return;
  }
  const int itab = resolve_ixti(link.book.sheet_names, stem);
  if (itab < 0) {
    tables.table_stem = std::move(stem);
  } else if (static_cast<std::size_t>(itab) + 1U == link.book.sheet_names.size()) {
    tables.table_itab = itab;
  }
}

/// `collected` reordered so the entries `wb.xti_order()` names come first, in that order; the rest keep their
/// traversal order. A hint entry that no longer resolves, or is not collected, is skipped.
void OrderByUseHint(const Workbook& wb, const std::vector<XlsbLinkTables>& links, std::vector<XtiEntry>& collected) {
  std::vector<XtiEntry> ordered;
  for (const XlsbExternSheetEntry& hint : wb.xti_order()) {
    std::optional<XtiEntry> xti;
    if (hint.external_book != 0U) {
      xti = ExternalSeedEntry(hint, links);
    } else if (hint.first.empty() && hint.last.empty() && !hint.unresolved) {
      xti = XtiEntry{0U, kXtiNoSheet, kXtiNoSheet};
    } else if (!hint.unresolved) {
      xti = LocalSpanXti(wb, hint.first, hint.last);
    }
    if (xti && std::find(collected.begin(), collected.end(), *xti) != collected.end() &&
        std::find(ordered.begin(), ordered.end(), *xti) == ordered.end()) {
      ordered.push_back(*xti);
    }
  }
  for (const XtiEntry& entry : collected) {
    AppendUnique(ordered, entry);
  }
  collected = std::move(ordered);
}

}  // namespace

namespace {

/// The `BrtExternSheet` table of a save: links and defined names on construction, then each sheet formula, then
/// the table formulas and the retained-tail merge in `finish`.
struct SheetRangeCollector {
  SheetRangeCollector(const Workbook& book, const std::vector<std::string>& names);
  void begin_sheet(std::size_t sheet_index) { itab = static_cast<std::int32_t>(sheet_index); }
  void visit(std::string_view formula, SheetFormulaSite site, const parser::AstNode* tree);
  Expected<SheetRangeTable, Error> finish();

  const Workbook& wb;
  const std::vector<std::string>& sheet_names;
  SheetRangeTable collected;
  std::unordered_set<std::uint64_t> seen;
  std::int32_t itab = -1;
};

SheetRangeCollector::SheetRangeCollector(const Workbook& book, const std::vector<std::string>& names)
    : wb(book), sheet_names(names) {
  for (const ExternalLinkRecord* link : written_external_links(wb)) {
    XlsbLinkTables tables;
    tables.index = link->index;
    tables.sheet_names = link->book.sheet_names;
    SetExternalTableSheet(*link, tables);
    for (const ExternalBookName& name : link->book.names) {
      tables.names.push_back(name.name);
    }
    collected.links.push_back(std::move(tables));
  }
  if (!collected.links.empty()) {
    collected.indexer = wb.external_book_indexer();
  }
  if (!wb.tables().empty()) {
    collected.tables = &wb.tables();
  }
  collected.retained_tables = xlsb_retained_tables(wb);
  for (const DefinedName& dn : wb.defined_names()) {
    CollectSheetRangesFromFormula(dn.formula, sheet_names, collected, seen, /*own_itab=*/-1,
                                  parser::name_body_options());
  }
}

void SheetRangeCollector::visit(std::string_view formula, SheetFormulaSite site, const parser::AstNode* tree) {
  if (site == SheetFormulaSite::kOwnRange) {
    collect_own_sheet_range(itab, collected, seen);
  } else {
    CollectSheetRangesFromFormula(formula, sheet_names, collected, seen, site == SheetFormulaSite::kRule ? itab : -1,
                                  {}, tree);
  }
}

Expected<SheetRangeTable, Error> SheetRangeCollector::finish() {
  // A table part's own formulas are encoded against the same tables.
  ForEachWrittenTableFormula(wb, [&](std::string_view formula, std::size_t) {
    CollectSheetRangesFromFormula(formula, sheet_names, collected, seen);
  });
  OrderByUseHint(wb, collected.links, collected.xti);
  auto ranges = SeedFromRetainedTails(wb, collected.links);
  if (!ranges) {
    return std::move(ranges.error());
  }
  std::vector<XtiEntry>& xti = ranges.value().xti;
  for (const XtiEntry& entry : collected.xti) {
    AppendUnique(xti, entry);
  }
  ranges.value().links = std::move(collected.links);
  auto& addin_books = ranges.value().addin_books;
  if (addin_books.empty()) {
    addin_books = std::move(collected.addin_books);
  } else if (!collected.addin_books.empty()) {
    // Keep each source name slot. Only newly encountered names are sorted and appended.
    auto& candidates = collected.addin_books.front();
    SortNamesByFold(candidates);
    for (std::string& name : candidates) {
      if (!ranges.value().find_addin_name(name)) {
        addin_books.front().push_back(std::move(name));
      }
    }
  }
  for (std::size_t book = 0; book < addin_books.size(); ++book) {
    const auto position = static_cast<std::uint32_t>(ranges.value().links.size() + book + 1U);
    const XtiEntry entry{position, kXtiNoSheet, kXtiNoSheet};
    AppendUnique(xti, entry);
  }
  ranges.value().indexer = collected.indexer;
  ranges.value().tables = collected.tables;
  ranges.value().retained_tables = std::move(collected.retained_tables);
  for (const XlsbRetainedTable& table : ranges.value().retained_tables) {
    ranges.value().reserved_table_ids.insert(table.id);
  }
  return ranges;
}

}  // namespace

/// Builds the `BrtExternSheet` table for the whole workbook: every
/// distinct sheet-qualified reference span (single-sheet `(itab, itab)`
/// or a genuine 3-D range `(itabFirst, itabLast)`) any sheet formula (see
/// `ForEachSheetFormula`) or defined-name formula needs, in first-encounter order. Every
/// `PtgRef3d` / `PtgArea3d` token this writer emits -- single- or
/// multi-sheet alike -- resolves its `ixti` through this one table:
/// once the workbook emits any `BrtExternSheet` entry, the reader
/// interprets *every* `ixti` as an index into it rather than a bare
/// sheet index (see `ptg_reader.cpp`'s `sheet_for_ixti` /
/// `sheet_range_for_ixti`), so single- and multi-sheet references
/// cannot use two different numbering schemes in the same file.
/// The `BrtName` slots are built over the same walk (see `BuildOrderedNames`).
Expected<SheetRangeTable, Error> BuildNameAndSheetRangeTables(const Workbook& wb,
                                                              const std::vector<std::string>& sheet_names,
                                                              std::vector<OrderedName>& ordered_names) {
  NameCollector names(wb);
  SheetRangeCollector ranges(wb, sheet_names);
  WalkSheetFormulas(wb, names, ranges);
  names.finish(ordered_names);
  return ranges.finish();
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
