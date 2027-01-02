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
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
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
#include "io/stored_cell_error.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/sheet_properties_records.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "sheet.h"
#include "sheet_layout_edit.h"
#include "style_resolve.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/heap_budget.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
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
// `cell` supplies the annotations of its text: the formatted runs, written
// as `<r>` in place of the `<t>`, and the kana annotation. When that is
// non-empty AND `value` is Text, the `<is>`
// block expands from `<is><t>{text}</t></is>` to
// `<is><t>{text}</t><rPh sb="S" eb="E"><t>{kana}</t></rPh>...<phoneticPr .../></is>`,
// one block per run in the order the run list holds them. The spans are
// emitted as stored rather than merged into one whole-string block:
// PHONETIC leaves the text outside every span in place, so a merged
// block would read kana over characters it does not cover.
// `Cell::phonetic_present` writes `<phoneticPr>` even when there is no run.
void AppendLiteralCellBody(std::string& out, const Value& literal, const Cell& cell,
                           const SharedStrings* shared_strings, std::uint32_t xf_index, std::uint32_t vm) {
  const Value value = stored_cell_value(literal);
  out.push_back('"');
  AppendStyleAttr(out, xf_index, false, cell.show_phonetic);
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
      out.append(std::to_string(shared_strings->index_of(value.as_text(), cell.phonetic_runs(), cell.phonetic_props,
                                                         cell.phonetic_present, cell.format_runs())));
      out.append("</v></c>");
      return;
    }
    out.append(" t=\"inlineStr\"><is>");
    AppendStringItemBody(out, value.as_text(), cell.phonetic_runs(), cell.phonetic_props, cell.phonetic_present,
                         cell.format_runs());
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

}  // namespace

const SharedRole* SharedRoles::find(std::uint32_t row, std::uint32_t col) const {
  const std::uint64_t key = dynamic_array_cell_key(row, col);
  const auto it = std::lower_bound(entries_.begin(), entries_.end(), key,
                                   [](const Entry& entry, std::uint64_t k) { return entry.key < k; });
  return it != entries_.end() && it->key == key ? &it->role : nullptr;
}

namespace {

// The attributes closing a shared `<f>`: `ca="1"` when `calculate_on_open`, then the group's `si`.
void AppendSharedFormulaAttrs(std::string& out, bool calculate_on_open, std::uint32_t si) {
  if (calculate_on_open) {
    emit_xsd_bool_attr(out, "ca", true);
  }
  append_xml_attr_uint(out, "si", si);
}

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
    out.append("<c r=\"");
    out.append(addr);
    AppendLiteralCellBody(out, Value::error(ErrorCode::Num), cell, shared_strings, xf, 0U);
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
      AppendSharedFormulaAttrs(out, calculate_on_open, shared->si);
      out.append("/>");
      AppendFormulaValue(out, shown);
      out.append("</c>");
      return true;
    } else if (shared != nullptr) {
      out.append("<f t=\"shared\" ref=\"");
      AppendFormulaRef(out, shared->ref.first_row, shared->ref.first_col, shared->ref.last_row, shared->ref.last_col);
      out.push_back('"');
      AppendSharedFormulaAttrs(out, calculate_on_open, shared->si);
      out.push_back('>');
    } else {
      out.append(calculate_on_open ? "<f ca=\"1\">" : "<f>");
    }
    out.insert(out.size() - 1U, xml_space_attr(formula));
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
  // body, and closes the </c>. The cell itself is forwarded
  // so its formatted runs and any <rPh> annotation captured at read time round-trips back
  // through the inline-string block, spans intact.
  out.append("<c r=\"");
  out.append(addr);
  AppendLiteralCellBody(out, cell.cached_value, cell, shared_strings, xf, vm);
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
  if (layout.thick_top) {
    emit_xsd_bool_attr(out, "thickTop", true);
  }
  if (layout.thick_bottom) {
    emit_xsd_bool_attr(out, "thickBot", true);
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
         layout.outline_level != 0U || layout.collapsed || layout.thick_top || layout.thick_bottom ||
         (zero_height && !layout.hidden) || RowStyleIsWritten(layout, style_plan, styled_column_crosses, zero_height);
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

Expected<void, Error> AppendSheetDataXml(std::string& out, const Sheet& sheet, xlsb::HostFunctionRecalc host,
                                         ExcelHost excel_host, const SharedStrings* shared_strings,
                                         std::uint32_t dynamic_array_cm_index, const xlsb::NameShapes& name_shapes,
                                         const parser::ExternalBookIndexer* indexer,
                                         const RichErrorVmMap* rich_error_vm, const CellStyleSavePlan* style_plan,
                                         const Workbook::SavedRecalcMarks* recalc_marks) {
  // Collect populated row indices and sort ascending so the output is
  // deterministic regardless of unordered_map iteration order.
  const auto& rows_map = sheet.rows();
  const auto& row_overrides = sheet.layout().row_overrides;

  // Spilled cells live in the spill table, not in the rows; gather their
  // columns per row so each is written where Excel writes it.
  std::uint64_t phantom_count = 0;
  sheet.for_each_spill_phantom([](CellAddress, void* ctx) { ++*static_cast<std::uint64_t*>(ctx); }, &phantom_count);
  RETURN_IF_ERROR(check_heap({phantom_count * kSpilledCellBytes}));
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
  ASSIGN_OR_RETURN(const SharedRoles shared_roles, CollectSharedRoles(sheet, name_shapes, host));
  MergedCellIndex merged_cells(sheet.merges());
  const bool default_observable = StyledColumnCrossesEveryRow(sheet.layout(), style_plan);
  const SheetFormatDefaults& format_defaults = sheet.format_defaults();
  const bool zero_height = format_defaults.zero_height;
  for (std::optional<std::uint32_t> next = saved_rows.next(); next; next = saved_rows.next()) {
    RETURN_IF_ERROR(check_room_to_append(out));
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
    return Expected<void, Error>::Ok();
  }
  out.append("</sheetData>");
  return Expected<void, Error>::Ok();
}

}  // namespace io
}  // namespace formulon
