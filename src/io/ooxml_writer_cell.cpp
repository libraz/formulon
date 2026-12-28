//
// Implementation of the OOXML cell/row/sheetData builder. Pure functions
// only: no zip plumbing, no I/O. The orchestrating writer in
// ooxml_writer.cpp wraps this output in the surrounding <worksheet>
// element and packages it into the .xlsx archive.
//
// Spill semantics:
//
//   * Anchor cell of a registered spill region: emit <f t="array" ref="...">
//     with ref= covering the spill footprint (the anchor cell alone when
//     the region is 1x1). That ref= is what lets Excel re-spill the
//     region on open; a bare t="array" with no ref reads back as a
//     legacy single-cell CSE array instead.
//   * Phantom cell (covered by an anchor's region but not the anchor
//     itself): written from the spill table as Excel writes it, a cached
//     value with no formula (`AppendPhantomCellXml`), so a reader that does
//     not recalculate sees the spilled values.
//
// oracle-verify: r14:spill="1" not emitted; verify against Mac Excel
// 16.108.1 if re-spill on load fails.

#include "io/ooxml_writer_cell.h"

#include <algorithm>
#include <cassert>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cell.h"
#include "cell_style_save_plan.h"
#include "io/data_table_xml.h"
#include "io/dynamic_array_formula.h"
#include "io/future_functions.h"
#include "io/ooxml/cell_ref_writer.h"
#include "io/ooxml/external_link_writer.h"
#include "io/ooxml/shared_strings_writer.h"
#include "io/phonetic_pr.h"
#include "io/shared_formula_groups.h"
#include "io/stored_cell_error.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/sheet_properties_records.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/ast_shift.h"
#include "phonetic.h"
#include "sheet.h"
#include "sheet_layout_edit.h"
#include "style_resolve.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "utils/dense_key_index.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"
#include "utils/strings.h"
#include "utils/xsd_bool.h"
#include "value.h"

namespace formulon {
namespace io {
namespace {

// ---------------------------------------------------------------------------
// Cell emission
// ---------------------------------------------------------------------------

// True when the explicit default style a spill phantom covers is written as
// `s="0"`. A blank's own explicit default is written bare (`<c r="..."/>`, as
// Excel does), but a phantom carries a value and reloads as a value cell,
// whose missing `s` would read as inheriting; the attribute keeps the
// explicit default across a Formulon reload. Excel itself treats an absent
// `s` and `s="0"` the same on a present cell.
bool PhantomForcesDefaultStyle(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell* stored) {
  const std::optional<StyleSlot> slot = sheet.cell_style_at(row, col);
  if (!slot || !slot->explicit_xf || slot->xf != 0U) {
    return false;
  }
  if (stored != nullptr && has_cell_content(*stored)) {
    return false;
  }
  const std::uint64_t end = static_cast<std::uint64_t>(col) + 1U;
  return !explicit_default_observable(sheet.layout(), row, col, end).empty();
}

// Emits an `s="N"` attribute when `xf_index` is non-zero. The default
// xf (index 0) is omitted for byte parity with Excel's writer unless `force`
// is set (see `PhantomForcesDefaultStyle`).
void AppendStyleAttr(std::string& out, std::uint32_t xf_index, bool force, bool show_phonetic = false) {
  if (xf_index != 0U || force) {
    append_xml_attr_uint(out, "s", xf_index);
  }
  if (show_phonetic) {
    emit_xsd_bool_attr(out, "ph", true);
  }
}

// The `vm=` of `(row, col)` in `rich_error_vm`, or 0 for none.
std::uint32_t VmAt(const RichErrorVmMap* rich_error_vm, std::uint32_t row, std::uint32_t col) {
  return rich_error_vm == nullptr ? 0U : rich_error_vm_at(*rich_error_vm, row, col);
}

// Emits `vm="N"` (a rich error's value metadata) when `vm` is non-zero.
// A formula's `ref` range, `first[:last]`, collapsed to one address for a one-cell range.
void AppendFormulaRef(std::string& out, std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                      std::uint32_t last_col) {
  out.append(a1::encode_a1(first_row, first_col));
  if (last_row != first_row || last_col != first_col) {
    out.push_back(':');
    out.append(a1::encode_a1(last_row, last_col));
  }
}

void AppendVmAttr(std::string& out, std::uint32_t vm) {
  if (vm != 0U) {
    append_xml_attr_uint(out, "vm", vm);
  }
}

// Emits the <c> element for an Error value at `addr`.
void AppendErrorCellXml(std::string& out, std::string_view addr, ErrorCode code, std::uint32_t xf_index,
                        bool show_phonetic) {
  out.append("<c r=\"");
  out.append(addr);
  out.append("\"");
  AppendStyleAttr(out, xf_index, false, show_phonetic);
  out.append(" t=\"e\"><v>");
  out.append(display_name(stored_cell_error(code)));
  out.append("</v></c>");
}

// Emits the body (the <v> or <is>...</is> child) for a non-formula cell
// holding `value`. Caller has already pre-screened NaN/Inf and Blank;
// Array/Ref/Lambda are defensively downgraded to #VALUE! since they
// should never appear in cell storage in practice.
//
// On entry, `out` already contains '<c r="ADDR"' (without the closing
// quote or '>'). This function emits the closing quote, the `s=` style
// attribute for a non-zero `xf_index`, any type attribute, the body, and
// the closing '</c>'. Routing the style attribute through here rather
// than through the caller is what keeps the type attribute and the
// `<v>`/`<is>` encoding identical for styled and unstyled cells.
//
// `phonetic` is the kana annotation associated with a Text-valued cell
// (empty when none). When non-empty AND `value` is Text, the `<is>`
// block expands from `<is><t>{text}</t></is>` to
// `<is><t>{text}</t><rPh sb="S" eb="E"><t>{kana}</t></rPh>...<phoneticPr .../></is>`,
// one block per run in the order the run list holds them. The spans are
// emitted as stored rather than merged into one whole-string block:
// PHONETIC leaves the text outside every span in place, so a merged
// block would read kana over characters it does not cover.
// `phonetic_present` writes `<phoneticPr>` even when there is no run.
void AppendLiteralCellBody(std::string& out, const Value& literal, const std::vector<PhoneticRun>& phonetic,
                           PhoneticProperties phonetic_props, bool phonetic_present,
                           const SharedStrings* shared_strings, std::uint32_t xf_index, bool show_phonetic,
                           std::uint32_t vm) {
  const Value value = stored_cell_value(literal);
  out.push_back('"');
  AppendStyleAttr(out, xf_index, false, show_phonetic);
  if (value.is_number()) {
    out.append("><v>");
    append_xml_number(out, value.as_number());
    out.append("</v></c>");
    return;
  }
  if (value.is_boolean()) {
    out.append(" t=\"b\"><v>");
    out.push_back(value.as_boolean() ? '1' : '0');
    out.append("</v></c>");
    return;
  }
  if (value.is_text()) {
    if (shared_strings != nullptr) {
      out.append(" t=\"s\"><v>");
      out.append(std::to_string(shared_strings->index_of(value.as_text(), phonetic, phonetic_props, phonetic_present)));
      out.append("</v></c>");
      return;
    }
    out.append(" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
    AppendXmlEscaped(out, value.as_text());
    out.append("</t>");
    append_phonetic_runs(out, phonetic, phonetic_props, phonetic_present);
    out.append("</is></c>");
    return;
  }
  if (value.is_error()) {
    out.append(" t=\"e\"");
    AppendVmAttr(out, vm);
    out.append("><v>");
    out.append(display_name(stored_cell_error(value.as_error())));
    out.append("</v></c>");
    return;
  }
  // Defensive fallback for Array/Ref/Lambda: cells should never store
  // these in the post-evaluation path (arrays land in the spill table;
  // Ref/Lambda are not yet first-class cell payloads). Surface #VALUE!
  // rather than crashing the writer.
  out.append(" t=\"e\"><v>");
  out.append(display_name(ErrorCode::Value));
  out.append("</v></c>");
}

// The `t=` a formula cell's cached value needs (none for a number); a
// non-finite number is stored as the error `<v>` below writes for it.
void AppendFormulaValueType(std::string& out, const Value& cached_value) {
  const Value cached = stored_cell_value(cached_value);
  if (cached.is_error() || (cached.is_number() && !std::isfinite(cached.as_number()))) {
    out.append(" t=\"e\"");
  } else if (cached.is_text()) {
    out.append(" t=\"str\"");
  } else if (cached.is_boolean()) {
    out.append(" t=\"b\"");
  }
}

// Appends a formula cell's cached value `<v>`.
void AppendFormulaValue(std::string& out, const Value& cached_value) {
  const Value cv = stored_cell_value(cached_value);
  // <v>: omit when blank (Excel will recalculate on load); downgrade
  // NaN/Inf number to #NUM! text inside <v>; otherwise emit normally.
  if (cv.is_blank()) {
    // No <v> at all.
  } else if (cv.is_number()) {
    const double v = cv.as_number();
    if (std::isfinite(v)) {
      out.append("<v>");
      append_xml_number(out, v);
      out.append("</v>");
    } else {
      out.append("<v>");
      out.append(display_name(ErrorCode::Num));
      out.append("</v>");
    }
  } else if (cv.is_boolean()) {
    out.append("<v>");
    out.push_back(cv.as_boolean() ? '1' : '0');
    out.append("</v>");
  } else if (cv.is_text()) {
    // Formula cells with text results inline the string in <v> rather
    // than the <is><t> form used by literal text cells. Excel accepts
    // both shapes for formula results. `xml:space="preserve"` mirrors
    // `AppendLiteralCellBody`'s `<is><t xml:space="preserve">`: Excel
    // trims leading/trailing whitespace from a cached string value on
    // reload unless this hint is present, and a cached formula result
    // is just as much a displayed string as a literal one.
    out.append("<v xml:space=\"preserve\">");
    AppendXmlEscaped(out, cv.as_text());
    out.append("</v>");
  } else if (cv.is_error()) {
    out.append("<v>");
    out.append(display_name(stored_cell_error(cv.as_error())));
    out.append("</v>");
  }
  // Array / Ref / Lambda cached values fall through with no <v>; the
  // engine evaluates on load.
}

// A spilled (non-anchor) cell as Excel 365 stores it: its own style, the
// value typed as a formula result's, and `<f ca="1"/>` when `calculate_on_open` (the anchor
// is recalculated every time or is marked for recalculation on open).
void AppendPhantomCellXml(std::string& out, std::uint32_t row, std::uint32_t col, std::uint32_t xf_index,
                          bool force_style, const Value& value, bool calculate_on_open, std::uint32_t vm) {
  out.append("<c r=\"");
  AppendCellRefForRef(out, row, col);
  out.append("\"");
  AppendStyleAttr(out, xf_index, force_style);
  AppendFormulaValueType(out, value);
  AppendVmAttr(out, stored_cell_value(value).is_error() ? vm : 0U);
  out.push_back('>');
  if (calculate_on_open) {
    out.append("<f ca=\"1\"/>");
  }
  AppendFormulaValue(out, value);
  out.append("</c>");
}

// ---------------------------------------------------------------------------
// Shared formulas
// ---------------------------------------------------------------------------

// `formula_root_for_save` of `cell` with `arena` cleared first; a parse lives until the next call on `arena`.
const parser::AstNode* CellFormulaRoot(const Cell& cell, Arena& arena) {
  arena.reset();
  return formula_root_for_save(cell, arena);
}

// A visited-cell key, column above row as the sheet's formula-cell index orders them, so the column-major walk
// probes within one block of the key table.
constexpr std::uint64_t VisitedKey(CellAddress at) noexcept {
  return (static_cast<std::uint64_t>(at.col) << 32U) | at.row;
}

// A formula cell of a shared-formula group.
struct GroupCell {
  CellAddress at;
  const Cell* cell;
};

// Whether `a` comes before `b` in row order.
bool RowOrderBefore(const CellAddress& a, const CellAddress& b) {
  return a.row != b.row ? a.row < b.row : a.col < b.col;
}

// The sharable members of the group over `ref` that no earlier group covered, in row order; the first is the
// master. The walk visits the formula cells inside `ref`, never its whole area, adding them to `seen` and their
// count to `*visited`.
std::vector<GroupCell> GroupMembers(const Sheet& sheet, const MergeRange& ref, DenseKeyIndex& seen,
                                    std::size_t* visited) {
  std::vector<GroupCell> members;
  const std::vector<Sheet::FormulaCellRef> cells =
      sheet.formula_cell_refs_in(ref.first_row, ref.first_col, ref.last_row, ref.last_col);
  *visited += cells.size();
  for (const Sheet::FormulaCellRef& found : cells) {
    if (!seen.insert(VisitedKey(found.at))) {
      continue;
    }
    const Cell* cell = found.cell;
    if (cell != nullptr && cell->shared_formula_member &&
        sharable_formula_cell(sheet, found.at.row, found.at.col, cell)) {
      members.push_back(GroupCell{found.at, cell});
    }
  }
  // The column-major walk already yields row order for a one-column or one-row ref.
  bool in_row_order = true;
  for (std::size_t i = 1; i < members.size() && in_row_order; ++i) {
    in_row_order = RowOrderBefore(members[i - 1].at, members[i].at);
  }
  if (in_row_order) {
    return members;
  }
  const auto by_row = [&members](std::uint32_t lhs, std::uint32_t rhs) {
    return RowOrderBefore(members[lhs].at, members[rhs].at);
  };
  std::vector<std::uint32_t> order;
  sorted_index_order(order, static_cast<std::uint32_t>(members.size()), make_index_less(by_row));
  apply_index_order(members, order);
  return members;
}

// Orders `entries` ascending by key. Keys are unique, since each cell joins one group at most, so no tie order
// matters; each key packs with its index into one integer for the plain integer sort.
void SortEntriesByKey(std::vector<SharedRoles::Entry>& entries) {
  bool ascending = true;
  for (std::size_t i = 1; i < entries.size() && ascending; ++i) {
    ascending = entries[i - 1].key < entries[i].key;
  }
  if (ascending) {
    return;
  }
  // `(row << 14 | col)` orders as `dynamic_array_cell_key` does while leaving 30 bits for the index.
  static_assert(Sheet::kMaxRows <= (1U << 20U) && Sheet::kMaxCols <= (1U << 14U), "packed shared-role key overflows");
  constexpr std::size_t kPackedIndexLimit = std::size_t{1} << 30U;
  if (entries.size() >= kPackedIndexLimit) {
    sort_by_index(entries,
                  [](const SharedRoles::Entry& lhs, const SharedRoles::Entry& rhs) { return lhs.key < rhs.key; });
    return;
  }
  std::vector<std::uint64_t> packed;
  packed.reserve(entries.size());
  for (std::size_t i = 0; i < entries.size(); ++i) {
    const std::uint64_t row = entries[i].key >> 32U;
    const std::uint64_t col = entries[i].key & 0xFFFFFFFFU;
    packed.push_back((((row << 14U) | col) << 30U) | i);
  }
  sort_ascending(packed);
  std::vector<std::uint32_t> order;
  order.reserve(packed.size());
  for (const std::uint64_t value : packed) {
    order.push_back(static_cast<std::uint32_t>(value & (kPackedIndexLimit - 1U)));
  }
  apply_index_order(entries, order);
}

// Whether `own` and `moved` format to the same text, call names compared with ASCII case folded as Excel groups
// them (measured); an identical tree answers without formatting either.
bool SameFormulaText(const parser::AstNode& own, const parser::AstNode& moved) {
  if (parser::ast_identical(own, moved, parser::CallNameFold::kAscii)) {
    assert(strings::to_ascii_lower(parser::format_formula(own)) ==
           strings::to_ascii_lower(parser::format_formula(moved)));
    return true;
  }
  return parser::format_formula(own) == parser::format_formula(moved);
}

}  // namespace

const SharedRole* SharedRoles::find(std::uint32_t row, std::uint32_t col) const {
  const std::uint64_t key = dynamic_array_cell_key(row, col);
  const auto it = std::lower_bound(entries_.begin(), entries_.end(), key,
                                   [](const Entry& entry, std::uint64_t k) { return entry.key < k; });
  return it != entries_.end() && it->key == key ? &it->role : nullptr;
}

SharedRoles CollectSharedRoles(const Sheet& sheet, const xlsb::NameShapes& name_shapes, xlsb::HostFunctionRecalc host) {
  SharedRoles roles;
  std::vector<SharedRoles::Entry>& entries = roles.entries_;
  std::uint32_t next_si = 0;
  Arena master_arena;
  Arena member_arena;
  Arena shift_arena;
  DenseKeyIndex seen;
  std::size_t visited = 0;
  for (const SharedFormulaGroup& group : sheet.shared_formula_groups()) {
    if (visited > 2U * seen.size() + kSharedRevisitSlack) {
      break;
    }
    const MergeRange& ref = group.ref;
    const std::vector<GroupCell> members = GroupMembers(sheet, ref, seen, &visited);
    if (members.empty()) {
      continue;
    }
    const CellAddress* at = &members.front().at;
    const parser::AstNode* root = CellFormulaRoot(*members.front().cell, master_arena);
    // A group Excel would refuse to open is written cell by cell.
    if (root == nullptr || xlsb::formula_recalc_flags(*root, name_shapes, host).calls_registered_host ||
        unshared_reference(*root, SharedGroupSite::kXlsxSave)) {
      continue;
    }
    const std::uint32_t si = next_si++;
    const std::size_t master_entry = entries.size();
    entries.push_back({dynamic_array_cell_key(at->row, at->col), SharedRole{si, true, ref, at->row, at->col, 1U}});
    for (std::size_t i = 1; i < members.size(); ++i) {
      const std::uint32_t row = members[i].at.row;
      const std::uint32_t col = members[i].at.col;
      const parser::AstNode* own = CellFormulaRoot(*members[i].cell, member_arena);
      shift_arena.reset();
      const parser::AstNode* moved = parser::shift_relative_refs(
          *root, shift_arena, static_cast<std::int32_t>(row) - static_cast<std::int32_t>(at->row),
          static_cast<std::int32_t>(col) - static_cast<std::int32_t>(at->col));
      if (own != nullptr && moved != nullptr && SameFormulaText(*own, *moved)) {
        entries.push_back({dynamic_array_cell_key(row, col), SharedRole{si, false, ref, at->row, at->col, 0U}});
        ++entries[master_entry].role.members;
      }
    }
  }
  SortEntriesByKey(entries);
  return roles;
}

namespace {

// Emits the <c> element for `(row, col)` into `out`. Returns true when a
// cell was written, false when the cell was suppressed (blank literal,
// phantom of a spill region).
//
// Spill anchor handling: if `(row, col)` is anchored, the formula is
// emitted with t="array" and the cached value (cells[0]) becomes the
// <v>. Phantoms are suppressed by the caller via spill_region_covering;
// this function trusts the caller and never re-checks.
//
// `shared` is the cell's verified shared-formula role, or null. `vm` is the
// cell's rich-error value metadata, 0 for none. `mark` is the cell's
// `Workbook::saved_recalc_marks` entry. `merged` and `member` are as `CellIsEmitted` takes them.
bool AppendCellXml(std::string& out, const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                   const SharedStrings* shared_strings, std::uint32_t dynamic_array_cm_index,
                   const xlsb::NameShapes& name_shapes, xlsb::HostFunctionRecalc host, ExcelHost excel_host,
                   const parser::ExternalBookIndexer* indexer, const SharedRole* shared, std::uint32_t vm,
                   const CellStyleSavePlan* style_plan, bool merged, bool member, RecalcMark mark) {
  const bool has_formula = !cell.formula_text.empty();
  const std::uint32_t xf = saved_cell_xf(style_plan, cell.xf_index, merged);
  if (!CellIsEmitted(sheet, row, col, cell, style_plan, merged, member)) {
    return false;
  }

  // The anchor of a What-If data table carries the `<f t="dataTable">`; the
  // other result cells are plain values.
  if (const DataTable* table = has_formula ? nullptr : sheet.data_table_anchored_at(row, col)) {
    out.append("<c r=\"");
    AppendCellRefForRef(out, row, col);
    out.append("\"");
    AppendStyleAttr(out, xf, false);
    AppendFormulaValueType(out, cell.cached_value);
    out.push_back('>');
    append_data_table_formula(out, *table);
    AppendFormulaValue(out, cell.cached_value);
    out.append("</c>");
    return true;
  }

  const std::string addr = a1::encode_a1(row, col);

  // Pre-screen NaN/Inf number literals so we never half-emit a cell tag.
  // Formula cells with non-finite cached values still emit the <f>; only
  // the <v> is downgraded.
  if (!has_formula && cell.cached_value.is_number() && !std::isfinite(cell.cached_value.as_number())) {
    AppendErrorCellXml(out, addr, ErrorCode::Num, xf, cell.show_phonetic);
    return true;
  }

  // A blank stored cell (phonetic state, or a format) is written as
  // `<c r="..." s="N"/>`; an explicit default is the bare `<c r="..."/>`.
  if (!has_formula && cell.cached_value.is_blank()) {
    out.append("<c r=\"");
    out.append(addr);
    out.append("\"");
    AppendStyleAttr(out, xf, false, cell.show_phonetic);
    out.append("/>");
    return true;
  }

  if (has_formula) {
    const SpillRegion* anchored = sheet.spill_region_at_anchor(row, col);
    // A spill anchor shows its region's first element, as the binary writer and the rich-value table do.
    const Value& shown = anchored != nullptr && !anchored->cells.empty() ? anchored->cells.front() : cell.cached_value;
    std::string_view formula = cell.formula_text;
    formula = strip_formula_prefix(formula);
    Arena formula_arena;  // holds the parse when the cell keeps no tree, until the cell is written
    const parser::AstNode* formula_root = formula_root_for_save(cell, formula_arena);
    // A dynamic-array formula keeps that form when it does not spill, or
    // Excel reads it with implicit intersection (`=@...`); it needs the
    // XLDAPR entry `cm=` names, so without one the plain form stays. A legacy
    // CSE block keeps `t="array"` alone, with its own extent as `ref`.
    const bool dynamic = dynamic_array_cm_index != 0U && is_dynamic_array_formula(cell);
    const bool cse = cell.array_block_rows != 0U;
    out.append("<c r=\"");
    out.append(addr);
    out.append("\"");
    // Attributes in Excel's order: style, the value's type (which must agree
    // with the cached <v> so a save/load round trip keeps it), then `cm=`.
    // `cm=` links a dynamic-array formula to the `xl/metadata.xml` XLDAPR
    // entry (see `FindDynamicArrayCellMetadataIndex` in ooxml_writer.cpp)
    // that tells Excel this `t="array"` is a modern spill rather than a
    // legacy CSE array on reopen; emitted only when the saved package
    // carries a resolved entry for it.
    // Excel keeps `ph` on constants and blanks only.
    AppendStyleAttr(out, xf, false);
    AppendFormulaValueType(out, shown);
    if (dynamic) {
      append_xml_attr_uint(out, "cm", dynamic_array_cm_index);
    }
    AppendVmAttr(out, stored_cell_value(shown).is_error() ? vm : 0U);
    out.push_back('>');

    // <f> with optional t="array" ref="..." for spill anchors. Modern
    // Excel marks a dynamic-array anchor with `t="array"` plus a `ref`
    // covering the spill footprint; the `ref` is what lets Excel re-spill
    // the region on open (a bare `t="array"` reads back as a legacy
    // single-cell CSE array). The formula text always begins with '=';
    // strip it before serialisation.
    // Excel stores `ca="1"` on a formula it recalculates every time, on a
    // dynamic-array formula whose spill is blocked, on a circular-reference
    // member or reader, on a stale formula and on one reading a volatile; a
    // dynamic-array anchor adds `aca="1"` for any of them, a legacy array only
    // for what its formula says.
    const CellRecalcFlags recalc =
        formula_cell_recalc_flags(sheet, row, col, cell, formula_root, name_shapes, host, mark);
    const bool always_calculates = recalc.always_calculates;
    const bool calculate_on_open = recalc.calculate_on_open;
    if (anchored != nullptr || dynamic || cse) {
      out.append(always_calculates ? "<f t=\"array\" aca=\"1\" ref=\"" : "<f t=\"array\" ref=\"");
      const std::uint32_t rows = cse ? cell.array_block_rows : anchored != nullptr ? anchored->rows : 1U;
      const std::uint32_t cols = cse ? cell.array_block_cols : anchored != nullptr ? anchored->cols : 1U;
      AppendFormulaRef(out, row, col, row + (rows > 0U ? rows - 1U : 0U), col + (cols > 0U ? cols - 1U : 0U));
      out.append(calculate_on_open ? "\" ca=\"1\">" : "\">");
    } else if (shared != nullptr && !shared->master) {
      // A member carries no text: a reader moves the master's to this cell.
      out.append("<f t=\"shared\"");
      if (calculate_on_open) {
        emit_xsd_bool_attr(out, "ca", true);
      }
      append_xml_attr_uint(out, "si", shared->si);
      out.append("/>");
      AppendFormulaValue(out, shown);
      out.append("</c>");
      return true;
    } else if (shared != nullptr) {
      out.append("<f t=\"shared\" ref=\"");
      AppendFormulaRef(out, shared->ref.first_row, shared->ref.first_col, shared->ref.last_row, shared->ref.last_col);
      out.push_back('"');
      if (calculate_on_open) {
        emit_xsd_bool_attr(out, "ca", true);
      }
      append_xml_attr_uint(out, "si", shared->si);
      out.push_back('>');
    } else {
      out.append(calculate_on_open ? "<f ca=\"1\">" : "<f>");
    }
    // Re-apply Excel's hidden storage prefixes (`_xlfn.` / `_xlfn._xlws.`
    // on the enumerated future functions, `_xlpm.` on LET / LAMBDA
    // parameters) so a real Excel reading this file resolves the modern
    // functions instead of showing #NAME?. `formula_text` was normalised
    // to the canonical formula-bar form on ingestion
    // (parser::strip_storage_prefixes). Parse it and re-serialise through the
    // storage formatter; on any parse failure fall back to the canonical
    // text unchanged.
    bool storage_emitted = false;
    if (formula_root != nullptr) {
      // A legacy formula stores no `@` where Excel's own implied one stands;
      // a CSE block intersects nothing.
      std::vector<const parser::AstNode*> implied_at;
      if (!cell.dynamic_array && !cse && anchored == nullptr) {
        implied_at = xlsb::legacy_intersections(*formula_root, name_shapes);
      }
      const std::vector<const parser::AstNode*> function_values = xlsb::function_value_refs(*formula_root, name_shapes);
      const std::string storage =
          parser::format_formula_storage(*formula_root, storage_call_speller(excel_host),
                                         {&call_binds_builtin, excel_host}, &implied_at, indexer, &function_values);
      // Only re-spell when the storage form differs in substance: a
      // storage prefix, an external book's `[N]`, or a bare sheet name that
      // needs quotes. The edit keeps the text's own whitespace where it can;
      // a classic formula's stored text is emitted verbatim below.
      if (NeedsStorageSpelling(*formula_root, storage)) {
        AppendXmlEscaped(out, parser::respell_storage_over_source(formula, storage));
        storage_emitted = true;
      }
    }
    if (!storage_emitted) {
      AppendXmlEscaped(out, formula);
    }
    out.append("</f>");

    AppendFormulaValue(out, shown);
    out.append("</c>");
    return true;
  }

  // Literal-value cell. AppendLiteralCellBody completes the opening tag
  // (closing quote + optional `s=` + optional type attribute), writes the
  // body, and closes the </c>. The cell's `phonetic_runs` are forwarded
  // so any <rPh> annotation captured at read time round-trips back
  // through the inline-string block, spans intact.
  out.append("<c r=\"");
  out.append(addr);
  AppendLiteralCellBody(out, cell.cached_value, cell.phonetic_runs, cell.phonetic_props, cell.phonetic_present,
                        shared_strings, xf, cell.show_phonetic, vm);
  return true;
}

// Appends OOXML-conformant `<row>` start-tag attributes derived from a
// `RowLayout` override. Caller has already emitted `<row r="N"`. Each
// override field is emitted only when it differs from the OOXML
// default (height -> none, hidden -> "0", outlineLevel -> 0); `hidden="0"`
// is never written. Excel emits `customHeight="1"` only for an explicit
// override, so an auto height stays auto across a save; a custom height with
// no height of its own states the sheet's default height. `default_observable`
// says a column style crosses the row, so a row style equal to xf 0 still
// differs from what the row would show without it. Under `merge_format` the row style is written as its merged entry.
void AppendRowOverrideAttrs(std::string& out, const RowLayout& layout, const CellStyleSavePlan* style_plan,
                            bool default_observable, const SheetFormatDefaults& defaults, bool merge_format) {
  if (layout.has_height || layout.height > 0.0) {
    out.append(" ht=\"");
    // Shortest round-trip spelling, the same one cell values use: a
    // recalc-save neither drifts the row metric nor respells 13.2 as
    // 13.199999999999999. Matches the column-width writer.
    append_xml_number(out, layout.height);
    out.append("\"");
    if (layout.custom_height) {
      emit_xsd_bool_attr(out, "customHeight", true);
    }
  } else if (layout.custom_height) {
    out.append(" ht=\"");
    append_xml_number(out, static_cast<double>(xlsb::default_row_height_twips(defaults)) / kTwipsPerPoint);
    out.append("\"");
    emit_xsd_bool_attr(out, "customHeight", true);
  }
  if (layout.hidden) {
    emit_xsd_bool_attr(out, "hidden", true);
  }
  // Kept as stored: Excel opens level 8 here; only the sheetFormatPr summary must stay within kMaxOutlineLevel.
  if (layout.outline_level != 0U) {
    append_xml_attr_uint(out, "outlineLevel", layout.outline_level);
  }
  if (layout.collapsed) {
    emit_xsd_bool_attr(out, "collapsed", true);
  }
  if (layout.show_phonetic) {
    emit_xsd_bool_attr(out, "ph", true);
  }
  if (RowStyleIsWritten(layout, style_plan, default_observable, defaults.zero_height)) {
    // OOXML row style is effective only with customFormat=1, which alone
    // reads as xf 0; Excel omits `s` for xf 0. A style equal to xf 0 is
    // written only where a column style crosses the row, as customFormat alone.
    const std::uint32_t xf = saved_cell_xf(style_plan, layout.style_xf, merge_format);
    if (xf != 0U) {
      append_xml_attr_uint(out, "s", xf);
    }
    emit_xsd_bool_attr(out, "customFormat", true);
  }
}

// Emits the <row> wrapper with all visible cells in the row. Returns true
// when at least one <c> was emitted (i.e. the <row> was actually written),
// false when the row collapsed to nothing (every cell was blank).
// `phantom_cols` lists the row's spill-covered columns other than anchors,
// ascending; a phantom wins over a stored entry in the same column. When
// `override_attrs` is non-empty it is appended to the `<row>` start-tag (between `r="N"` and the closing `>`), allowing
// the caller to merge per-row layout overrides without reshaping the body. When the row body collapses to nothing but
// `keep_empty_row` holds (`RowWrittenWithoutCells`), an empty self-closing `<row r="N" .../>` is still emitted so the
// override survives the round-trip, attributes or not;
// `implicit_hidden` adds `hidden="1"` to a written row that has no override under `zeroHeight`.
// `recalc_marks` is this sheet's `Workbook::saved_recalc_marks`, null for none.
bool AppendRowXml(std::string& out, const Sheet& sheet, std::uint32_t row, const RowCells& row_cells,
                  const std::vector<EmittedRun>& runs, const std::vector<std::uint32_t>& phantom_cols,
                  std::string_view override_attrs, bool keep_empty_row, bool implicit_hidden,
                  const SharedStrings* shared_strings, std::uint32_t dynamic_array_cm_index,
                  const xlsb::NameShapes& name_shapes, xlsb::HostFunctionRecalc host, ExcelHost excel_host,
                  std::unordered_map<std::uint64_t, bool>& calculate_on_open_by_anchor,
                  const parser::ExternalBookIndexer* indexer, const SharedRoles& shared_roles,
                  const RichErrorVmMap* rich_error_vm, const CellStyleSavePlan* style_plan,
                  MergedCellIndex& merged_cells, const Workbook::SavedRecalcMarks* recalc_marks) {
  // Write straight into `out`; a row that ends up with no content is truncated away.
  const std::size_t row_start = out.size();
  out.append("<row");
  append_xml_attr_uint(out, "r", row + 1U);
  if (!override_attrs.empty()) {
    out.append(override_attrs);
  }
  if (implicit_hidden) {
    emit_xsd_bool_attr(out, "hidden", true);
  }
  out.push_back('>');
  const std::size_t body_start = out.size();
  auto emit_phantom = [&](std::uint32_t col, const Cell* stored) {
    const SpillRegion* region = sheet.spill_region_covering(row, col);
    if (region == nullptr) {
      return;
    }
    const std::uint64_t key = dynamic_array_cell_key(region->anchor_row, region->anchor_col);
    auto it = calculate_on_open_by_anchor.find(key);
    if (it == calculate_on_open_by_anchor.end()) {
      const Cell* anchor = sheet.cell_at(region->anchor_row, region->anchor_col);
      // A spilled cell is marked as its anchor's `<f>` is.
      const bool calculate_on_open =
          anchor != nullptr &&
          formula_cell_recalc_flags(sheet, region->anchor_row, region->anchor_col, *anchor, name_shapes, host,
                                    recalc_mark_at(recalc_marks, region->anchor_row, region->anchor_col))
              .calculate_on_open;
      it = calculate_on_open_by_anchor.emplace(key, calculate_on_open).first;
    }
    const std::size_t idx =
        static_cast<std::size_t>(row - region->anchor_row) * region->cols + (col - region->anchor_col);
    const Value value = idx < region->cells.size() ? region->cells[idx] : Value::blank();
    const bool force_style = PhantomForcesDefaultStyle(sheet, row, col, stored);
    AppendPhantomCellXml(out, row, col, saved_cell_xf(style_plan, select_effective_xf(sheet, row, col).xf_index),
                         force_style, value, it->second, VmAt(rich_error_vm, row, col));
  };
  // Blank formatted columns, written as `<c r="..." s="N"/>` (bare for xf 0).
  auto run = runs.begin();
  std::uint64_t run_col = run != runs.end() ? run->first : UINT64_MAX;
  const auto advance_run_past = [&](std::uint64_t col) {
    while (run != runs.end() && run_col <= col) {
      run_col = col + 1U;
      if (run_col >= run->end) {
        ++run;
        run_col = run != runs.end() ? run->first : UINT64_MAX;
      }
    }
  };
  // Three-way merge in column order; a phantom wins over a stored cell and
  // over a run column, and a stored cell and a run never share a column.
  auto entry = row_cells.begin();
  const auto entries_end = row_cells.end();
  auto phantom = phantom_cols.begin();
  while (entry != entries_end || phantom != phantom_cols.end() || run != runs.end()) {
    const std::uint32_t entry_col = entry != entries_end ? (*entry).col : UINT32_MAX;
    const std::uint32_t phantom_col = phantom != phantom_cols.end() ? *phantom : UINT32_MAX;
    if (run_col < entry_col && run_col < phantom_col) {
      // Run columns up to the next stored cell or phantom.
      const std::uint64_t stop = std::min<std::uint64_t>({run->end, entry_col, phantom_col});
      for (std::uint64_t col = run_col; col < stop; ++col) {
        out.append("<c r=\"");
        AppendCellRefForRef(out, row, static_cast<std::uint32_t>(col));
        out.push_back('"');
        AppendStyleAttr(
            out, saved_cell_xf(style_plan, run->xf, merged_cells.covers(row, static_cast<std::uint32_t>(col))), false);
        out.append("/>");
      }
      advance_run_past(stop - 1U);
      continue;
    }
    if (phantom_col <= entry_col) {
      emit_phantom(phantom_col, phantom_col == entry_col ? &(*entry).cell : nullptr);
      if (phantom_col == entry_col) {
        ++entry;
      }
      advance_run_past(phantom_col);
      ++phantom;
      continue;
    }
    const RowCells::Entry e = *entry;
    (void)AppendCellXml(out, sheet, row, e.col, e.cell, shared_strings, dynamic_array_cm_index, name_shapes, host,
                        excel_host, indexer, shared_roles.find(row, e.col), VmAt(rich_error_vm, row, e.col), style_plan,
                        merged_cells.covers(row, e.col), merged_cells.covers_member(row, e.col),
                        recalc_mark_at(recalc_marks, row, e.col));
    ++entry;
  }
  if (out.size() == body_start) {
    if (!keep_empty_row) {
      out.resize(row_start);
      return false;
    }
    out.pop_back();
    out.append("/>");
    return true;
  }
  out.append("</row>");
  return true;
}

// True when the plan writes the merged entry of xf 0, the axis format of a merge spanning a whole axis.
bool WritesAxisFormat(const CellStyleSavePlan* style_plan) {
  return style_plan != nullptr && style_plan->merged_cell_xf_index(0U) != style_plan->cell_xf_index(0U);
}

// True when a column or row keeps its own style under an axis format: a style the plan does not write as xf 0.
bool KeepsOwnStyle(bool has_style, std::uint32_t style_xf, const CellStyleSavePlan& style_plan) {
  return axis_has_own_style(has_style, style_xf) && !style_plan.collapsed_to_default(style_xf);
}

// `columns` with each span joined to the next when they touch and every attribute a save writes is equal, as Excel
// writes adjacent equal columns as one.
std::vector<SavedColumn> JoinEqualColumns(std::vector<SavedColumn> columns, const CellStyleSavePlan* style_plan) {
  const auto written_xf = [style_plan](const SavedColumn& c) -> std::uint64_t {
    if (c.merged_style) {
      return std::uint64_t{1} << 32U;
    }
    if (!c.layout.has_style) {
      return 0U;
    }
    return style_plan != nullptr ? style_plan->cell_xf_index(c.layout.style_xf) : c.layout.style_xf;
  };
  const auto same = [&](const SavedColumn& a, const SavedColumn& b) {
    const ColumnLayout& x = a.layout;
    const ColumnLayout& y = b.layout;
    const bool x_width = HasExplicitColumnWidth(x);
    return x_width == HasExplicitColumnWidth(y) &&
           (!x_width || (x.width == y.width && x.custom_width == y.custom_width)) && written_xf(a) == written_xf(b) &&
           x.hidden == y.hidden && x.outline_level == y.outline_level && x.collapsed == y.collapsed &&
           x.show_phonetic == y.show_phonetic;
  };
  std::vector<SavedColumn> out;
  out.reserve(columns.size());
  for (SavedColumn& column : columns) {
    SavedColumn* last = out.empty() ? nullptr : &out.back();
    if (last != nullptr && last->layout.first <= last->layout.last && column.layout.first <= column.layout.last &&
        static_cast<std::uint64_t>(last->layout.last) + 1U == column.layout.first && same(*last, column)) {
      last->layout.last = column.layout.last;
    } else {
      out.push_back(std::move(column));
    }
  }
  return out;
}

// The union of `spans`, ascending and disjoint.
std::vector<std::pair<std::uint32_t, std::uint32_t>> SpanUnion(
    std::vector<std::pair<std::uint32_t, std::uint32_t>> spans) {
  sort_by_index(spans, [](const auto& a, const auto& b) { return a.first < b.first; });
  std::vector<std::pair<std::uint32_t, std::uint32_t>> out;
  for (const auto& span : spans) {
    if (!out.empty() && static_cast<std::uint64_t>(out.back().second) + 1U >= span.first) {
      out.back().second = std::max(out.back().second, span.second);
    } else {
      out.push_back(span);
    }
  }
  return out;
}

}  // namespace

bool StyledColumnCrossesEveryRow(const SheetLayout& layout, const CellStyleSavePlan* style_plan) {
  return std::any_of(layout.columns.begin(), layout.columns.end(), [&](const ColumnLayout& col) {
    return col.has_style && col.style_xf != 0U &&
           !(style_plan != nullptr && style_plan->collapsed_to_default(col.style_xf));
  });
}

bool RowStyleIsWritten(const RowLayout& layout, const CellStyleSavePlan* style_plan, bool styled_column_crosses,
                       bool zero_height) {
  return layout.has_style && (styled_column_crosses || (zero_height && !layout.hidden) ||
                              !(style_plan != nullptr && style_plan->collapsed_to_default(layout.style_xf)));
}

bool RowWrittenWithoutCells(const RowLayout& layout, const CellStyleSavePlan* style_plan, bool styled_column_crosses,
                            bool zero_height) {
  return layout.has_height || layout.height > 0.0 || layout.custom_height || layout.hidden ||
         layout.outline_level != 0U || layout.collapsed || (zero_height && !layout.hidden) ||
         RowStyleIsWritten(layout, style_plan, styled_column_crosses, zero_height);
}

bool CellIsEmitted(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                   const CellStyleSavePlan* style_plan, bool merged, bool member) {
  if (member) {
    return true;
  }
  const bool collapsed = style_plan != nullptr && !merged && style_plan->collapsed_to_default(cell.xf_index);
  if (!cell.formula_text.empty() || !cell.cached_value.is_blank() || (cell.xf_index != 0U && !collapsed) ||
      cell.show_phonetic) {
    return true;
  }
  return (cell.has_explicit_xf || collapsed) &&
         !explicit_default_observable(sheet.layout(), row, col, static_cast<std::uint64_t>(col) + 1U).empty();
}

std::vector<std::pair<std::uint32_t, std::uint32_t>> written_merge_rows(const Sheet& sheet) {
  std::vector<std::pair<std::uint32_t, std::uint32_t>> out;
  if (!merges_write_members(sheet.merges())) {
    return out;
  }
  for (const MergeRange& merge : sheet.merges()) {
    if (!merge_spans_whole_axis(merge)) {
      out.emplace_back(merge.first_row, merge.last_row);
    }
  }
  return out;
}

std::vector<SavedColumn> saved_columns(const Sheet& sheet, const CellStyleSavePlan* style_plan) {
  const std::vector<ColumnLayout>& spans = sheet.layout().columns;
  std::vector<std::pair<std::uint32_t, std::uint32_t>> formatted;
  if (WritesAxisFormat(style_plan)) {
    for (const MergeRange& merge : sheet.merges()) {
      if (merge_formats_columns(merge)) {
        formatted.emplace_back(merge.first_col, merge.last_col);
      }
    }
  }
  formatted = SpanUnion(std::move(formatted));
  std::vector<SavedColumn> out;
  out.reserve(spans.size() + 2U * formatted.size());
  if (formatted.empty()) {
    for (const ColumnLayout& span : spans) {
      out.push_back(SavedColumn{span, false});
    }
    return JoinEqualColumns(std::move(out), style_plan);
  }
  // Appends the pieces of `span` over columns [first, last]; those inside `formatted` carry the axis format, the
  // others are written only when `outside` holds.
  const auto add_pieces = [&](const ColumnLayout& span, std::uint64_t first, std::uint64_t last, bool outside) {
    const auto piece = [&](std::uint64_t lo, std::uint64_t hi, bool merged_style) {
      SavedColumn column{span, merged_style};
      column.layout.first = static_cast<std::uint32_t>(lo);
      column.layout.last = static_cast<std::uint32_t>(hi);
      out.push_back(column);
    };
    std::uint64_t at = first;
    for (const auto& [lo, hi] : formatted) {
      if (hi < at) {
        continue;
      }
      if (lo > last) {
        break;
      }
      if (lo > at && outside) {
        piece(at, lo - 1U, false);
      }
      const std::uint64_t end = std::min<std::uint64_t>(hi, last);
      piece(std::max<std::uint64_t>(lo, at), end, true);
      at = end + 1U;
    }
    if (at <= last && outside) {
      piece(at, last, false);
    }
  };
  std::uint64_t next = 0;
  for (const ColumnLayout& span : spans) {
    if (span.first > span.last || span.last >= Sheet::kMaxCols) {
      out.push_back(SavedColumn{span, false});
      continue;
    }
    if (span.first > next) {
      add_pieces(ColumnLayout{}, next, span.first - 1U, false);
    }
    if (KeepsOwnStyle(span.has_style, span.style_xf, *style_plan)) {
      out.push_back(SavedColumn{span, false});
    } else {
      add_pieces(span, span.first, span.last, true);
    }
    next = std::max<std::uint64_t>(next, static_cast<std::uint64_t>(span.last) + 1U);
  }
  if (next < Sheet::kMaxCols) {
    add_pieces(ColumnLayout{}, next, Sheet::kMaxCols - 1U, false);
  }
  return JoinEqualColumns(std::move(out), style_plan);
}

std::vector<std::pair<std::uint32_t, std::uint32_t>> merge_format_rows(const Sheet& sheet,
                                                                       const CellStyleSavePlan* style_plan) {
  std::vector<std::pair<std::uint32_t, std::uint32_t>> rows;
  if (WritesAxisFormat(style_plan)) {
    for (const MergeRange& merge : sheet.merges()) {
      if (merge_formats_rows(merge)) {
        rows.emplace_back(merge.first_row, merge.last_row);
      }
    }
  }
  return SpanUnion(std::move(rows));
}

bool row_takes_merge_format(const std::vector<std::pair<std::uint32_t, std::uint32_t>>& format_rows,
                            const RowLayout* layout, std::uint32_t row, const CellStyleSavePlan* style_plan) {
  if (format_rows.empty() || style_plan == nullptr ||
      (layout != nullptr && KeepsOwnStyle(layout->has_style, layout->style_xf, *style_plan))) {
    return false;
  }
  const auto after = std::upper_bound(format_rows.begin(), format_rows.end(), row,
                                      [](std::uint32_t at, const auto& span) { return at < span.first; });
  return after != format_rows.begin() && std::prev(after)->second >= row;
}

SavedRowSweep::SavedRowSweep(std::vector<std::uint32_t> points,
                             std::vector<std::pair<std::uint32_t, std::uint32_t>> intervals)
    : points_(std::move(points)), intervals_(std::move(intervals)) {
  sort_ascending(points_);
  sort_by_index(intervals_, [](const auto& a, const auto& b) { return a.first < b.first; });
}

std::optional<std::uint32_t> SavedRowSweep::next() {
  constexpr std::uint64_t kDone = UINT64_MAX;
  while (point_ < points_.size() && points_[point_] < cursor_) {
    ++point_;
  }
  while (interval_ < intervals_.size() && intervals_[interval_].first <= cursor_) {
    covered_end_ = std::max<std::uint64_t>(covered_end_, static_cast<std::uint64_t>(intervals_[interval_].second) + 1U);
    ++interval_;
  }
  // Past every interval reached so far, jump to the nearer of the next point and the next interval.
  if (cursor_ >= covered_end_) {
    const std::uint64_t point = point_ < points_.size() ? points_[point_] : kDone;
    const std::uint64_t start = interval_ < intervals_.size() ? intervals_[interval_].first : kDone;
    cursor_ = std::min(point, start);
    if (cursor_ == kDone) {
      return std::nullopt;
    }
  }
  return static_cast<std::uint32_t>(cursor_++);
}

std::optional<SheetDimension> sheet_dimension(const Sheet& sheet, const CellStyleSavePlan* style_plan) {
  const auto collapsed = [style_plan](std::uint32_t xf) {
    return style_plan != nullptr && style_plan->collapsed_to_default(xf);
  };
  using Span = std::optional<std::pair<std::uint32_t, std::uint32_t>>;
  const auto widen = [](Span& span, std::uint32_t lo, std::uint32_t hi) {
    span = span ? std::make_pair(std::min(span->first, lo), std::max(span->second, hi)) : std::make_pair(lo, hi);
  };
  Span rows;
  Span cols;
  std::unordered_set<std::uint32_t> phantom_rows;
  MergedCellIndex merged_cells(sheet.merges());
  for (const CellAddress& phantom : sheet.spill_phantom_addresses()) {
    widen(rows, phantom.row, phantom.row);
    widen(cols, phantom.col, phantom.col);
    phantom_rows.insert(phantom.row);
  }
  for (const auto& [row, cells] : sheet.rows()) {
    bool written = false;
    for (const auto& [col, cell] : cells) {
      const bool merged = !merged_cells.empty() && merged_cells.covers(row, col);
      if (CellIsEmitted(sheet, row, col, cell, style_plan, merged, merged && merged_cells.covers_member(row, col))) {
        widen(cols, col, col);
        written = true;
      }
    }
    const RowEmitPlan plan = row_emit_plan(sheet, row, cells, phantom_rows.count(row) != 0U, style_plan,
                                           merged_cells.empty() ? nullptr : &merged_cells.spans(row),
                                           merged_cells.empty() ? nullptr : &merged_cells.member_spans(row));
    if (!plan.runs.empty()) {
      widen(cols, plan.runs.front().first, static_cast<std::uint32_t>(plan.runs.back().end - 1U));
      written = true;
    }
    if (written || plan.as_row_format) {
      widen(rows, row, row);
    }
  }
  const SheetLayout& layout = sheet.layout();
  const bool default_observable = StyledColumnCrossesEveryRow(layout, style_plan);
  const bool zero_height = sheet.format_defaults().zero_height;
  for (const RowLayout& entry : layout.row_overrides) {
    if (entry.row < Sheet::kMaxRows && RowWrittenWithoutCells(entry, style_plan, default_observable, zero_height)) {
      widen(rows, entry.row, entry.row);
    }
  }
  // A column whose format differs from column XFD's widens the used range, an unformatted one included, as Excel
  // saves it: a format running on to XFD reads as the sheet's own.
  struct FormatRun {
    std::uint32_t first;
    std::uint32_t last;
    std::optional<std::uint32_t> xf;
  };
  std::vector<FormatRun> runs;
  for (const SavedColumn& column : saved_columns(sheet, style_plan)) {
    const ColumnLayout& span = column.layout;
    const bool styled = column.merged_style || (span.has_style && span.style_xf != 0U && !collapsed(span.style_xf));
    runs.push_back(
        FormatRun{span.first, span.last, styled ? std::optional<std::uint32_t>(span.style_xf) : std::nullopt});
  }
  sort_by_index(runs, [](const FormatRun& a, const FormatRun& b) { return a.first < b.first; });
  const std::optional<std::uint32_t> edge =
      !runs.empty() && runs.back().last == Sheet::kMaxCols - 1U ? runs.back().xf : std::nullopt;
  std::uint32_t next = 0;
  for (const FormatRun& run : runs) {
    if (edge.has_value() && run.first > next) {
      widen(cols, next, run.first - 1U);
    }
    if (run.xf != edge) {
      widen(cols, run.first, run.last);
    }
    next = run.last + 1U;
  }
  // Every row of a whole-row merge is written as a row format, its own or the axis format.
  for (const auto& [first, last] : merge_format_rows(sheet, style_plan)) {
    widen(rows, first, last);
  }
  // Every member of a merged range is written, except in a merge spanning a whole axis or on a sheet past the cap.
  const bool write_members = merges_write_members(sheet.merges());
  for (const MergeRange& merge : sheet.merges()) {
    if (write_members && !merge_spans_whole_axis(merge)) {
      widen(rows, merge.first_row, merge.last_row);
      widen(cols, merge.first_col, merge.last_col);
    }
  }
  // A note's or a thread's anchor cell counts as used, written or not, as Excel saves it.
  for (const CellComment& note : sheet.comments()) {
    widen(rows, note.row, note.row);
    widen(cols, note.col, note.col);
  }
  for (const ThreadedComment& thread : sheet.threaded_comments()) {
    widen(rows, thread.row, thread.row);
    widen(cols, thread.col, thread.col);
  }
  if (!rows && !cols) {
    return std::nullopt;
  }
  const std::pair<std::uint32_t, std::uint32_t> row_span = rows.value_or(std::make_pair(0U, 0U));
  const std::pair<std::uint32_t, std::uint32_t> col_span = cols.value_or(std::make_pair(0U, 0U));
  return SheetDimension{row_span.first, col_span.first, row_span.second, col_span.second};
}

void AppendSheetDataXml(std::string& out, const Sheet& sheet, xlsb::HostFunctionRecalc host, ExcelHost excel_host,
                        const SharedStrings* shared_strings, std::uint32_t dynamic_array_cm_index,
                        const xlsb::NameShapes& name_shapes, const parser::ExternalBookIndexer* indexer,
                        const RichErrorVmMap* rich_error_vm, const CellStyleSavePlan* style_plan,
                        const Workbook::SavedRecalcMarks* recalc_marks) {
  // Collect populated row indices and sort ascending so the output is
  // deterministic regardless of unordered_map iteration order.
  const auto& rows_map = sheet.rows();
  const auto& row_overrides = sheet.layout().row_overrides;

  // Spilled cells live in the spill table, not in the rows; gather their
  // columns per row so each is written where Excel writes it.
  std::unordered_map<std::uint32_t, std::vector<std::uint32_t>> phantom_cols;
  for (const CellAddress& phantom : sheet.spill_phantom_addresses()) {
    phantom_cols[phantom.row].push_back(phantom.col);
  }
  for (auto& [row, cols] : phantom_cols) {
    (void)row;
    sort_ascending(cols);
  }

  // Union of populated, spilled and override rows. Rows that have only an
  // override (no cells) still need to surface so the override survives
  // a save/load round-trip.
  std::vector<std::uint32_t> row_indices;
  row_indices.reserve(rows_map.size() + phantom_cols.size() + row_overrides.size());
  for (const auto& kv : rows_map) {
    row_indices.push_back(kv.first);
  }
  for (const auto& kv : phantom_cols) {
    row_indices.push_back(kv.first);
  }
  for (const RowLayout& ro : row_overrides) {
    if (rows_map.find(ro.row) == rows_map.end()) {
      row_indices.push_back(ro.row);
    }
  }
  // The rows of every merge whose members are written are written too, and so are those a whole-row merge formats.
  const std::vector<std::pair<std::uint32_t, std::uint32_t>> format_rows = merge_format_rows(sheet, style_plan);
  std::vector<std::pair<std::uint32_t, std::uint32_t>> row_intervals = written_merge_rows(sheet);
  row_intervals.insert(row_intervals.end(), format_rows.begin(), format_rows.end());
  SavedRowSweep saved_rows(std::move(row_indices), std::move(row_intervals));

  const std::size_t sheet_data_start = out.size();
  out.append("<sheetData>");
  const std::size_t rows_start = out.size();
  // Sentinel empty span used when a row has no override; avoids a
  // per-row default-construction of std::string.
  static const RowCells kEmptyRow;
  static const std::vector<std::uint32_t> kNoPhantoms;
  std::unordered_map<std::uint64_t, bool> calculate_on_open_by_anchor;
  const SharedRoles shared_roles = CollectSharedRoles(sheet, name_shapes, host);
  MergedCellIndex merged_cells(sheet.merges());
  const bool default_observable = StyledColumnCrossesEveryRow(sheet.layout(), style_plan);
  const SheetFormatDefaults& format_defaults = sheet.format_defaults();
  const bool zero_height = format_defaults.zero_height;
  for (std::optional<std::uint32_t> next = saved_rows.next(); next; next = saved_rows.next()) {
    const std::uint32_t row = *next;
    std::string override_attrs;
    const RowLayout* row_layout = find_row_override(sheet.layout(), row);
    // Under zeroHeight a present row is visible unless it says otherwise; an entry-less row is hidden.
    const bool implicit_hidden = zero_height && row_layout == nullptr;
    auto cells_it = rows_map.find(row);
    const RowCells& row_cells = (cells_it != rows_map.end()) ? cells_it->second : kEmptyRow;
    const auto phantoms_it = phantom_cols.find(row);
    const RowEmitPlan plan = row_emit_plan(sheet, row, row_cells, phantoms_it != phantom_cols.end(), style_plan,
                                           merged_cells.empty() ? nullptr : &merged_cells.spans(row),
                                           merged_cells.empty() ? nullptr : &merged_cells.member_spans(row));
    // The row's explicit defaults become its own xf-0 row format; a whole-row merge's axis format is its merged entry.
    const bool merge_format = row_takes_merge_format(format_rows, row_layout, row, style_plan);
    RowLayout converted;
    if (plan.as_row_format || merge_format) {
      if (row_layout != nullptr) {
        converted = *row_layout;
      }
      converted.row = row;
      converted.has_style = true;
      converted.style_xf = 0U;
      row_layout = &converted;
    }
    if (row_layout != nullptr) {
      AppendRowOverrideAttrs(override_attrs, *row_layout, style_plan, default_observable, format_defaults,
                             merge_format);
    }
    const bool keep_empty_row =
        row_layout != nullptr && RowWrittenWithoutCells(*row_layout, style_plan, default_observable, zero_height);
    AppendRowXml(out, sheet, row, row_cells, plan.runs,
                 phantoms_it != phantom_cols.end() ? phantoms_it->second : kNoPhantoms, override_attrs, keep_empty_row,
                 implicit_hidden, shared_strings, dynamic_array_cm_index, name_shapes, host, excel_host,
                 calculate_on_open_by_anchor, indexer, shared_roles, rich_error_vm, style_plan, merged_cells,
                 recalc_marks);
  }

  if (out.size() == rows_start) {
    // Self-closing form keeps the empty-sheet output identical to the
    // pre-cell-writer skeleton, which downstream tests already pin.
    out.resize(sheet_data_start);
    out.append("<sheetData/>");
    return;
  }
  out.append("</sheetData>");
}

}  // namespace io
}  // namespace formulon
