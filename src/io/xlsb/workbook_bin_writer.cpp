//
// Implementation of the `xl/workbook.bin` stream writer. See
// `io/xlsb/workbook_bin_writer.h`.

#include "io/xlsb/workbook_bin_writer.h"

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

#include "builtin_defined_names.h"
#include "cf/cf_types.h"
#include "external_book.h"
#include "external_link.h"
#include "io/abs_path.h"
#include "io/dynamic_array_formula.h"
#include "io/external_link_use.h"
#include "io/future_functions.h"
#include "io/sheet_formula_sites.h"
#include "io/sheet_ids.h"
#include "io/sparkline_groups.h"
#include "io/xlsb/external_link_writer.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/name_record_flags.h"
#include "io/xlsb/protection_records.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/table_records.h"
#include "io/xlsb/workbook_props_records.h"
#include "io/xml_utils.h"
#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "parser/parser.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "sheet_name.h"
#include "unknown_relationship.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/xsd_bool.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

// The BrtACBegin Excel writes around BrtAbsPath15: one ACProductVersion,
// version 0x0F03, fileExtension set.
constexpr std::uint8_t kAbsPathAcBegin[] = {0x01, 0x00, 0x03, 0x0f, 0x00, 0x80};

/// The BrtACBegin / BrtAbsPath15 / BrtACEnd block naming the location's
/// folder (`abs_path_text`), as Excel writes it after BrtWbProp; nothing
/// when the location has no folder.
void emit_abs_path(std::vector<std::uint8_t>& dst, const Workbook& wb) {
  const std::string url = abs_path_text(wb);
  if (url.empty()) {
    return;
  }
  std::vector<std::uint8_t> payload;
  emit_xlwidestring(payload, url);
  emit_record(dst, kAcBegin, ByteSpan{kAbsPathAcBegin, sizeof(kAbsPathAcBegin)});
  emit_record(dst, kBrtAbsPath15, payload);
  emit_empty_record(dst, kAcEnd);
}

}  // namespace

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
  const parser::AstNode* root = tree;
  if (root == nullptr) {
    parser::Parser p(formula, arena, opts);
    root = p.parse();
    if (root == nullptr || !p.errors().empty()) {
      return;
    }
  }
  // The visibility rule `name_shapes` applies when the cell is encoded.
  const NameShapes visible_names = [&](const parser::AstNode& node) {
    NameShape shape;
    if (node.kind() != parser::NodeKind::NameRef) {
      return shape;
    }
    const auto it = find_name_key(defined_scopes, node.as_name());
    if (it != defined_scopes.end() &&
        std::any_of(it->second.begin(), it->second.end(),
                    [scope_sheet_id](std::int32_t s) { return s < 0 || s == scope_sheet_id; })) {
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
    const std::vector<std::int32_t>& scopes = it->second;
    const bool visible = std::any_of(scopes.begin(), scopes.end(),
                                     [scope_sheet_id](std::int32_t s) { return s < 0 || s == scope_sheet_id; });
    if (!visible && invisible_seen.insert(text).second) {
      invisible.push_back(std::move(text));
    }
  }
}

/// The text a name's `BrtName` record stores: a built-in drops `_xlnm.`.
std::string_view RecordNameText(std::string_view name) {
  if (strings::case_insensitive_starts_with(name, parser::kNamePrefix) &&
      !builtin_name_english(name.substr(parser::kNamePrefix.size())).empty()) {
    name.remove_prefix(parser::kNamePrefix.size());
  }
  return name;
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

/// The `BrtName` slots of a save: defined names on construction, then each sheet formula, then the table formulas
/// and the ordering in `finish`.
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
        std::any_of(raw_definition->second.begin(), raw_definition->second.end(),
                    [&](std::int32_t scope) { return scope < 0 || scope == candidate.scope_sheet_id; })) {
      return;
    }
    if (!has_udf_prefix && bare_definition != defined_scopes.end() &&
        std::any_of(bare_definition->second.begin(), bare_definition->second.end(),
                    [&](std::int32_t scope) { return scope < 0 || scope == candidate.scope_sheet_id; })) {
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
  const parser::AstNode* root = tree;
  if (root == nullptr) {
    parser::Parser p(formula, arena, opts);
    root = p.parse();
    if (root == nullptr || !p.errors().empty()) {
      return;
    }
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

/// The leading entries of the `BrtExternSheet` table: the source
/// workbook's table, in its `ixti` order, when a retained sheet tail holds
/// a block that may reference it, so those verbatim indices keep naming
/// the same sheets. Another workbook's entry is re-pointed at its link's
/// position in `links`. Fails when an entry no longer names a sheet it can
/// be bound to (renamed or removed since load, or an unbound link), since
/// the retained bytes would then reference the wrong sheet.
Expected<SheetRangeTable, Error> SeedFromRetainedTails(const Workbook& wb, const std::vector<XlsbLinkTables>& links) {
  SheetRangeTable seed;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    const XlsbSheetTail& tail = wb.sheet(i).xlsb_tail();
    if (tail.extern_sheets.empty() || !TailHoldsFutureRecord(tail)) {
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
      if (entry.deleted_sheet) {
        seed.xti.push_back(XtiEntry{0U, kXtiDeletedSheet, kXtiDeletedSheet});
        continue;
      }
      const std::size_t first = wb.sheet_index_by_name(entry.first);
      const std::size_t last = wb.sheet_index_by_name(entry.last);
      if (entry.unresolved || first >= wb.sheet_count() || last >= wb.sheet_count()) {
        return make_error(FormulonErrorCode::kIoXlsbRetainedPartStale,
                          "retained XLSB sheet records reference a sheet this workbook no longer has",
                          std::string(kWriteXlsbContext) + " sheet=" + wb.sheet(i).name() + " ref=" + entry.first);
      }
      seed.xti.push_back(XtiEntry{0U, static_cast<std::int32_t>(first), static_cast<std::int32_t>(last)});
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
      const std::size_t first = wb.sheet_index_by_name(hint.first);
      const std::size_t last = wb.sheet_index_by_name(hint.last);
      if (first < wb.sheet_count() && last < wb.sheet_count()) {
        xti = XtiEntry{0U, static_cast<std::int32_t>(first), static_cast<std::int32_t>(last)};
      }
    }
    if (xti && std::find(collected.begin(), collected.end(), *xti) != collected.end() &&
        std::find(ordered.begin(), ordered.end(), *xti) == ordered.end()) {
      ordered.push_back(*xti);
    }
  }
  for (const XtiEntry& entry : collected) {
    if (std::find(ordered.begin(), ordered.end(), entry) == ordered.end()) {
      ordered.push_back(entry);
    }
  }
  collected = std::move(ordered);
}

/// The number of links listed before `BrtSupSelf`: it sits before the first link whose first XTI follows the first
/// self XTI (an unreferenced link counts as following). None when no XTI names this workbook.
std::optional<std::size_t> SelfSupBookSlot(const SheetRangeTable& table) {
  const auto self = std::find_if(table.xti.begin(), table.xti.end(), [](const XtiEntry& e) { return e.book == 0U; });
  if (self == table.xti.end()) {
    return std::nullopt;
  }
  for (std::size_t slot = 0; slot < table.links.size(); ++slot) {
    const auto use =
        std::find_if(table.xti.begin(), table.xti.end(), [slot](const XtiEntry& e) { return e.book == slot + 1U; });
    if (use == table.xti.end() || use > self) {
      return slot;
    }
  }
  return table.links.size();
}

/// The `iSupBook` of an XTI naming `book` when `BrtSupSelf` follows `self_slot` links.
std::uint32_t SupBookOrdinal(const std::optional<std::size_t>& self_slot, std::uint32_t book) {
  if (book == 0U) {
    return static_cast<std::uint32_t>(*self_slot);
  }
  return book - 1U + (self_slot && book - 1U >= *self_slot ? 1U : 0U);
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
    if (std::find(xti.begin(), xti.end(), entry) == xti.end()) {
      xti.push_back(entry);
    }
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
    if (std::find(xti.begin(), xti.end(), entry) == xti.end()) {
      xti.push_back(entry);
    }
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

namespace {

/// Emits one `BrtExternSheet` record. Byte layout verified against a
/// real Excel-365-produced `xl/workbook.bin` (see `workbook_bin_reader.cpp`'s
/// `DecodeExternSheet`, the decoder counterpart): `count(u32)` followed
/// by `count` entries of `(iSupBook, itabFirst, itabLast)` as three
/// `i32`s each, `iSupBook` indexing the supporting books `BuildWorkbookBin`
/// lists before it.
void EmitExternSheet(std::vector<std::uint8_t>& body, const SheetRangeTable& ranges) {
  std::vector<std::uint8_t> p;
  emit_u32(p, static_cast<std::uint32_t>(ranges.xti.size()));
  const std::optional<std::size_t> self_slot = SelfSupBookSlot(ranges);
  for (const XtiEntry& entry : ranges.xti) {
    emit_u32(p, SupBookOrdinal(self_slot, entry.book));
    emit_u32(p, static_cast<std::uint32_t>(entry.first));
    emit_u32(p, static_cast<std::uint32_t>(entry.last));
  }
  emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtExternSheet), p);
}

/// Emits one `BrtName` record. Byte layout verified against a real
/// Excel-365-produced `xl/workbook.bin` (see `workbook_bin_reader.cpp`'s
/// `DecodeWorkbookNames`, the decoder counterpart):
///   flags (u32: fHidden 0x1, fFunc 0x2, fProc 0x8, fCalcExp 0x10,
///   fGrp bits 6-14, fFutureFunction 0x20000) + chKey (u8) + itab (i32, `-1` = workbook
///   scope) + cch (u32) + cch x UTF-16LE name + cce (u32) + cce bytes rgce +
///   cb (u32) + cb bytes rgcb + the trailing strings.
/// `formula` is the name's own bare expression text (no leading `=`,
/// matching `<definedName>`'s XML text content); an empty string emits
/// a zero-length `rgce` (the hidden future-function / LET-parameter
/// placeholders this writer registers carry no real formula body — real
/// Excel stores a `#NAME?` placeholder there, which is not required for
/// this writer's own reader to round-trip the name table). For a placeholder,
/// `calc_exp` is the `fCalcExp` bit an `.xlsb` source declared it with; empty
/// keeps the bit Excel gives a newly declared one.
/// BrtName fields held among a `<definedName>`'s unmodelled attributes.
struct NameRecordAttrs {
  std::uint32_t flags = 0;  // fPublished, fWorkbookParam
  std::uint16_t function_group = 0;
  std::uint8_t ch_key = 0;
  std::uint32_t unwritten = 0;  // attributes BrtName has no field for
};

NameRecordAttrs ParseNameRecordAttrs(std::string_view extra_attrs) {
  NameRecordAttrs out;
  if (extra_attrs.empty()) {
    return out;
  }
  std::string xml = "<n";
  xml.append(extra_attrs);
  xml.append("/>");
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size())) {
    out.unwritten = 1;
    return out;
  }
  for (const pugi::xml_attribute& attr : doc.document_element().attributes()) {
    const std::string_view key = attr.name();
    const std::string_view value = attr.value();
    // A malformed or out-of-range group reads as one past the mask, so it counts as unwritten.
    const std::uint32_t group =
        key == "functionGroupId" ? parse_xml_u32_attr_strict(attr).value_or(kBrtNameGroupMask + 1U) : 0U;
    if (key == "publishToServer") {
      out.flags |= read_xsd_bool(attr, false) ? kBrtNameFlagPublished : 0U;
    } else if (key == "workbookParameter") {
      out.flags |= read_xsd_bool(attr, false) ? kBrtNameFlagWorkbookParam : 0U;
    } else if (key == "functionGroupId" && group <= kBrtNameGroupMask) {
      out.function_group = static_cast<std::uint16_t>(group);
    } else if (key == "shortcutKey" && value.size() == 1U && static_cast<unsigned char>(value[0]) < 0x80U) {
      // chKey is one byte; a key outside ASCII has no encoding in it.
      out.ch_key = static_cast<std::uint8_t>(value[0]);
    } else {
      ++out.unwritten;
    }
  }
  return out;
}

Expected<void, Error> EmitName(std::vector<std::uint8_t>& body, const std::string& name, std::string_view formula,
                               std::int32_t itab, bool hidden, std::optional<bool> calc_exp, NameMacroKind macro_kind,
                               bool macro_future_function, std::uint16_t function_group, std::string_view comment,
                               std::string_view extra_attrs, const std::vector<std::string>& sheet_names,
                               const SheetRangeTable& sheet_ranges, const NameTable& name_table, ExcelHost host) {
  // Names carrying Excel's hidden storage prefixes are not ordinary
  // defined names: `_xlfn.<FN>` registers a post-2007 "future function"
  // and `_xlpm.<param>` a LET / LAMBDA parameter. Real Excel stores each
  // with a specific flag word (fHidden | fFunc | fFutureFunction for the
  // former, the proc-parameter flags for the latter), a PtgErr(#NAME?)
  // placeholder body, and five trailing null strings. A cell's future-
  // function call resolves through the matching BrtName's ilbl, so these
  // flags and the placeholder body must match Excel byte-for-byte or the
  // callee shows up as #NAME? on load. A prefixed name Excel does not know
  // (`_xlfn.FOOBAR`) is an ordinary undefined-name stub instead.
  const bool is_param =
      strings::starts_with(name, parser::kParamPrefix) || strings::starts_with(name, parser::kOptionalParamPrefix);
  const bool is_function_value = strings::starts_with(name, parser::kEtaPrefix);
  std::string_view callee(name);
  const bool xlfn = strings::starts_with(callee, parser::kFnPrefix);
  callee.remove_prefix(xlfn ? parser::kFnPrefix.size() : 0U);
  if (strings::starts_with(callee, parser::kWsPrefix)) {
    callee.remove_prefix(parser::kWsPrefix.size());
  }
  const bool is_future_fn = xlfn && (has_storage_prefix(callee) || DeclaresHiddenNameOnly(callee));
  const bool is_placeholder = is_param || is_future_fn || is_function_value;
  std::uint32_t flags;
  std::string_view text(name);
  const NameRecordAttrs attrs = ParseNameRecordAttrs(extra_attrs);
  // Every placeholder is a hidden fFutureFunction macro name.
  constexpr std::uint32_t kPlaceholder = kBrtNameFlagFutureFunction | kBrtNameFlagProc | kBrtNameFlagHidden;
  if (is_param) {
    flags = kPlaceholder | kBrtNameFlagCalcExp;
  } else if (is_function_value) {
    flags = kPlaceholder;
  } else if (is_future_fn) {
    flags = kPlaceholder | kBrtNameFlagFunc;
  } else {
    flags = (hidden ? kBrtNameFlagHidden : 0U) | attrs.flags;
    const std::uint16_t group = function_group != 0U ? function_group : attrs.function_group;
    flags |= (static_cast<std::uint32_t>(group) & kBrtNameGroupMask) << kBrtNameGroupShift;
    if (macro_kind != NameMacroKind::kNone) {
      flags |= kBrtNameFlagProc;
      flags |= macro_kind == NameMacroKind::kFunction ? kBrtNameFlagFunc : 0U;
      flags |= macro_future_function ? kBrtNameFlagFutureFunction : 0U;
    }
    // A built-in is stored as its English name with fBuiltin, without the `_xlnm.` prefix.
    text = RecordNameText(name);
    if (text.size() != name.size()) {
      flags |= kBrtNameFlagBuiltin;
    }
  }
  if (is_placeholder && calc_exp.has_value()) {
    flags = (flags & ~kBrtNameFlagCalcExp) | (*calc_exp ? kBrtNameFlagCalcExp : 0U);
  }
  std::vector<std::uint8_t> p;
  emit_u32(p, flags);  // grbit (flags word)
  emit_u8(p, attrs.ch_key);
  emit_u32(p, static_cast<std::uint32_t>(itab));
  emit_xlwidestring(p, text);
  if (is_placeholder) {
    emit_u32(p, 2);    // cce
    emit_u8(p, 0x1C);  // PtgErr
    emit_u8(p, 0x1D);  // #NAME? error code
    emit_u32(p, 0);    // cb
  } else if (formula.empty()) {
    emit_u32(p, 0);  // cce
    emit_u32(p, 0);  // cb
  } else {
    Arena arena;
    parser::Parser parser(formula, arena, parser::name_body_options());
    parser::AstNode* root = parser.parse();
    if (root == nullptr || !parser.errors().empty()) {
      return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                        "xlsb writer: defined-name formula failed to parse for Ptg encoding",
                        std::string("context=xlsb_writer name=") + name);
    }
    if (calc_exp.value_or(false)) {
      p[0] |= 0x10U;  // fCalcExp (grbit bit 4)
    }
    // A defined-name body's root reference stays reference class.
    ASSIGN_OR_RETURN(const EncodedFormula encoded,
                     encode_ptgs(*root, sheet_names, sheet_ranges, name_table, PtgRootClass::kReference, host));
    emit_u32(p, static_cast<std::uint32_t>(encoded.rgce.size()));
    p.insert(p.end(), encoded.rgce.begin(), encoded.rgce.end());
    emit_u32(p, static_cast<std::uint32_t>(encoded.rgcb.size()));
    p.insert(p.end(), encoded.rgcb.begin(), encoded.rgcb.end());
  }
  // Trailing BrtName strings ([MS-XLSB] §2.4.649). Excel rejects a
  // BrtName that stops after the formula. A plain defined name carries
  // just the comment (a null `XLNullableWideString` when absent, matching
  // Excel's own encoding for a name whose Name Manager "Comment" field
  // was never set -- not a zero-length string); a future-function /
  // proc-parameter placeholder carries five strings (comment plus four
  // further unused strings, always null -- these are internal storage
  // artifacts with no Name Manager entry a comment could attach to),
  // matching real Excel output.
  if (is_placeholder) {
    for (int i = 0; i < 5; ++i) {
      emit_u32(p, 0xFFFFFFFFU);  // null XLNullableWideString
    }
  } else {
    emit_xlnullablewidestring(p, comment.empty() ? std::nullopt : std::make_optional(comment));
    // A macro name carries four more strings, null in Excel's saves; a record without them does not open.
    for (int i = 0; macro_kind != NameMacroKind::kNone && i < 4; ++i) {
      emit_u32(p, 0xFFFFFFFFU);
    }
  }
  emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtName), p);
  return Expected<void, Error>::Ok();
}

}  // namespace

std::uint32_t unwritten_name_attrs(const DefinedName& name) {
  return ParseNameRecordAttrs(name.extra_attrs).unwritten;
}

// ---------------------------------------------------------------------------
// Workbook stream (xl/workbook.bin)
// ---------------------------------------------------------------------------

Expected<std::vector<std::uint8_t>, Error> BuildWorkbookBin(const Workbook& wb,
                                                            const std::vector<OrderedName>& ordered_names,
                                                            const std::vector<NameShape>& shapes,
                                                            const SheetRangeTable& sheet_ranges,
                                                            const std::vector<std::string>& sheet_names,
                                                            const std::vector<std::string>& link_rel_ids) {
  std::vector<std::uint8_t> body;
  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginBook));

  // File version and workbook properties precede the sheet bundle.
  emit_file_version(body, wb.file_version_xml());
  // A `<workbookPr>` attribute without a field is reported by the writer.
  emit_wb_prop(body, wb.workbook_pr_xml(), wb.date1904());
  emit_abs_path(body, wb);
  // Excel places the protection records between BrtWbProp and the views.
  RETURN_IF_ERROR(emit_book_protection(body, wb.workbook_protection_xml()));
  // The first window's itabCur is the active sheet, which must be a
  // tab-selected one; a mismatch made Excel show every tab selected.
  emit_book_views(body, wb.book_views_xml(), wb.active_sheet(), wb.sheet_count());

  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginBundleShs));
  const std::vector<std::uint32_t> sheet_ids = assign_sheet_ids(wb);
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    // BrtBundleSh ([MS-XLSB] §2.4.304):
    //   hsState    : u32 (0 = visible, 1 = hidden, 2 = very hidden)
    //   iTabID     : u32 (sheet id)
    //   strRelID   : XLNullableWideString
    //   strName    : XLWideString
    std::vector<std::uint8_t> p;
    // `SheetVisibility` is numbered to match `hsState`, so the model state
    // is the field value.
    const auto hs_state = static_cast<std::uint32_t>(wb.sheet(i).view().visibility());
    emit_u32(p, hs_state);      // hsState
    emit_u32(p, sheet_ids[i]);  // iTabID
    const std::string rid = rel_id_text(i + 1U);
    emit_xlnullablewidestring(p, std::optional<std::string_view>{rid});
    emit_xlwidestring(p, wb.sheet(i).name());
    emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBundleSh), p);
  }
  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtEndBundleShs));

  // BrtExternSheet: every distinct sheet-qualified reference span this
  // workbook's formulas need an `ixti` for (single- and multi-sheet
  // alike; see `BuildNameAndSheetRangeTables`'s doc comment for why both share
  // this one table). Omitted entirely when no formula uses a qualified
  // reference and there is no external link or add-in call, matching the fallback the
  // reader's `sheet_for_ixti` / `sheet_range_for_ixti` already implement
  // for that case.
  //
  // The record MUST be wrapped in the externals block: a bare
  // `BrtExternSheet` outside `BrtBeginExternals ... BrtEndExternals` is an
  // out-of-place record that makes Excel reject the package. The block lists
  // the supporting books in Excel's order: existing links and `BrtSupSelf`
  // at its retained slot, then each add-in supporting book and its names.
  // Every external link is listed, referenced or not, so a reload finds each
  // part. Retained XTIs keep their slots; new XTIs follow them.
  if (!sheet_ranges.xti.empty() || !link_rel_ids.empty()) {
    emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginExternals));
    const std::optional<std::size_t> self_slot = SelfSupBookSlot(sheet_ranges);
    const auto emit_self = [&] { emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtSupSelf)); };
    for (std::size_t k = 0; k < link_rel_ids.size(); ++k) {
      if (self_slot && *self_slot == k) {
        emit_self();
      }
      const std::string& rel_id = link_rel_ids[k];
      std::vector<std::uint8_t> p;
      emit_xlwidestring(p, rel_id);
      emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtSupBookSrc), p);
    }
    if (self_slot && *self_slot >= link_rel_ids.size()) {
      emit_self();
    }
    for (const auto& names : sheet_ranges.addin_books) {
      emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtSupAddin));
      for (const std::string& name : names) {
        std::vector<std::uint8_t> p;
        emit_xlwidestring(p, name);
        emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtSupAddinName), p);
      }
    }
    EmitExternSheet(body, sheet_ranges);
    emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtEndExternals));
  }

  // BrtName table: every genuine defined name (hidden per its own OOXML
  // `hidden` flag) followed by every future-function callee / defined
  // name `collect_ptg_names` needed a `PtgName` reference for that
  // wasn't already a defined name (the `_xlfn.` / `_xlpm.` records
  // hidden, a stub for an undefined name not). `ordered_names` is built once by `BuildOrderedNames`
  // and shared with every sheet's cell encoder so `ilbl` assignments
  // stay consistent workbook-wide. A defined name's slot names its entry
  // by `defined_index`, so every defined name emits exactly one record at
  // the `ilbl` the encoder assigned it.
  //
  // A name's own formula resolves other names from the scope the name
  // itself lives in, the same rule a cell formula follows, so each entry
  // encodes against a table built for its `local_sheet_id`. The tables
  // are memoized per scope: workbooks routinely carry many names in the
  // same scope and each table is a full pass over the name list.
  std::unordered_map<std::int32_t, NameTable> scoped_tables;
  auto table_for_scope = [&](std::int32_t scope_sheet_id) -> const NameTable& {
    auto it = scoped_tables.find(scope_sheet_id);
    if (it == scoped_tables.end()) {
      it = scoped_tables.emplace(scope_sheet_id, BuildNameTableForScope(wb, ordered_names, scope_sheet_id)).first;
    }
    return it->second;
  };
  // A placeholder the source declared keeps the `fCalcExp` bit it was read with, matched case-insensitively; any other
  // takes the bit its first occurrence in save order created it with.
  std::unordered_map<std::string, bool> placeholder_marks;
  for (const Workbook::XlsbPlaceholderMark& mark : wb.xlsb_placeholder_marks()) {
    placeholder_marks.emplace(strings::to_ascii_upper(mark.name), mark.calc_exp);
  }
  for (std::size_t i = 0; i < ordered_names.size(); ++i) {
    if (const std::optional<std::size_t> k = ordered_names[i].defined_index; k.has_value()) {
      const DefinedName& dn = wb.defined_names()[*k];
      RETURN_IF_ERROR(EmitName(body, dn.name, dn.formula, dn.local_sheet_id, dn.hidden, shapes[*k].calc_exp,
                               dn.macro_kind, dn.macro_future_function, dn.function_group, dn.comment, dn.extra_attrs,
                               sheet_names, sheet_ranges, table_for_scope(dn.local_sheet_id), wb.excel_profile().host));
    } else {
      // Placeholders carry no formula body, so the table they are handed is
      // never consulted; the workbook-scope one keeps the call uniform. A
      // stub for an undefined name is not hidden, as Excel saves it.
      const OrderedName& slot = ordered_names[i];
      const auto mark = placeholder_marks.find(strings::to_ascii_upper(slot.name));
      const std::optional<bool> calc_exp =
          mark != placeholder_marks.end() ? std::optional<bool>(mark->second) : slot.calc_exp;
      RETURN_IF_ERROR(EmitName(body, slot.name, /*formula=*/{}, slot.itab, /*hidden=*/false, calc_exp,
                               NameMacroKind::kNone, /*macro_future_function=*/false, /*function_group=*/0U,
                               /*comment=*/{}, /*extra_attrs=*/{}, sheet_names, sheet_ranges, table_for_scope(-1),
                               wb.excel_profile().host));
    }
  }

  // BrtCalcProp follows the BrtName table; omitted like a default `<calcPr>`.
  const XlsbCalcProps calc_props = calc_props_for_save(wb);
  if (!calc_props_are_default(calc_props)) {
    emit_calc_prop(body, calc_props);
    emit_calc_features(body, wb.calc_features());
  }

  // The Compatibility Version stamp in its own FRT block, last before BrtEndBook, as Excel writes it.
  if (const std::optional<std::uint32_t> version = wb.compatibility_stamp(); version.has_value()) {
    emit_frt_begin(body, kWorkbookCompatibilityVersionFrt);
    std::vector<std::uint8_t> payload;
    emit_u32(payload, 0U);
    emit_u32(payload, wb.compatibility_warn_below().value_or(0U));
    emit_u32(payload, *version);
    emit_record(body, kWorkbookCompatibilityVersion, payload);
    emit_empty_record(body, kFrtEnd);
  }
  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtEndBook));
  return body;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
