//
// OOXML `<c>` (cell) element parser. Decodes a single cell node from a
// `sheet*.xml` document into a (row, col, value, formula) tuple suitable
// for handoff to `Workbook::set_cell_value` / `set_cell_formula`. The
// surrounding `<sheetData>` walk and shared-formula bookkeeping live in
// `sheet_reader.{h,cpp}`; this header is the leaf that touches one `<c>`
// at a time.
//
// Shared-strings handling: when a cell carries `t="s"`, this slice does
// not yet resolve the index against the workbook's shared-string table
// (Bundle 2.3 will). Instead the parser surfaces the index through
// `ParsedCell::sst_index` and sets `is_sst_index = true`; the consumer
// records the (row, col, sst_index) triple in a side table for later
// resolution and writes a `Text("")` placeholder into the cell.

#ifndef FORMULON_IO_CELL_PARSER_H_
#define FORMULON_IO_CELL_PARSER_H_

#include <cstddef>
#include <cstdint>
#include <deque>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "merge_range.h"
#include "phonetic.h"
#include "pugixml.hpp"
#include "text_run.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"

namespace formulon {
namespace io {

/// Outcome of parsing a single OOXML `<c>` element.
///
/// `value` carries the literal payload as decoded from `<v>` / `<is>`. For
/// shared-string cells (`t="s"`) the parser stores `Text("")` and surfaces
/// the SST index via `sst_index`; the caller resolves it in a follow-up
/// bundle.
///
/// The text payload of `value` (when applicable) is a non-owning
/// `string_view` into the `text_storage` argument supplied by the caller
/// to `parse_cell_element`. The caller therefore controls text lifetime
/// directly: typically by appending into a workbook-lifetime
/// `std::deque<std::string>` so subsequent appends do not invalidate
/// earlier views.
struct ParsedCell {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  /// Empty when the cell has no formula. Otherwise the formula text WITHOUT
  /// the leading `=` (OOXML convention; `Workbook::set_cell_formula` accepts
  /// both spellings, but we strip the `=` here to keep the contract narrow).
  std::string formula;
  /// The literal / cached value:
  ///   * `Bool`  — parsed by `parse_cell_bool` when `t="b"`
  ///   * `Error` — parsed by `parse_cell_error` when `t="e"`, or #NULL! for an
  ///               overflowing number
  ///   * `Number` — parsed by `parse_cell_number` (default or `t="n"`)
  ///   * `Text`  — concatenation of all `<t>` text nodes inside `<is>` when
  ///               `t="inlineStr"` (rich-text `<r>` children are walked in
  ///               document order; their fonts are in `format_runs`). Backed
  ///               by an entry appended into the caller's `text_storage`.
  ///   * `Text("")` — placeholder when `t="s"`; the SST index is in
  ///                  `sst_index`, with `is_sst_index = true`
  ///   * `Blank` — when `<v>` and `<is>` are both absent, or the payload is one
  ///               Excel cannot read
  Value value = Value::blank();
  /// True only when `value` came from a successfully parsed `t="d"` ISO
  /// 8601 date payload. The decoder keeps that payload on the canonical
  /// 1900 serial axis; the sheet reader applies the workbook's 1904 offset
  /// once, immediately before storing the literal or formula cache.
  bool is_iso_date = false;
  /// Bundle 2.3 hand-off: when `t="s"`, the parser surfaces the SST index
  /// here instead of resolving it. The reader records (row, col,
  /// sst_index) in a side table and replaces the placeholder text once the
  /// SST is loaded.
  bool is_sst_index = false;
  std::uint32_t sst_index = 0;
  /// One run per `<rPh>` annotation attached to the cell's `<is>`
  /// (inline-string) block, in document order, each carrying the surface-
  /// text span it covers. Empty when the cell has no `<is>` block or the
  /// block carries no `<rPh>`. SST-referenced cells (`t="s"`) carry their
  /// phonetic on the matching SST `<si>` instead, surfaced via
  /// `SharedStringTable::phonetic_for_entries`. The runs own their kana
  /// and do not depend on `text_storage`.
  std::vector<PhoneticRun> phonetic_runs;
  /// The `<phoneticPr>` sibling of those runs, defaulted when the block
  /// carries none. Only meaningful when `phonetic_runs` is non-empty.
  PhoneticProperties phonetic_props;
  /// True when `phonetic_props` came from an explicit `<phoneticPr>`.
  bool phonetic_pr_present = false;
  /// The formatted runs of the `<is>` block (`read_item_runs`). An SST cell takes them from
  /// `SharedStringTable::format_for_entries`.
  std::vector<TextRun> format_runs;
  /// `<c ph="1">`: the cell shows its phonetic guide.
  bool show_phonetic = false;
  /// Index into the workbook's `StylesTable::cell_xfs`, sourced from the
  /// `s=` attribute on the `<c>` element. Defaults to `0` (the default
  /// xf) when the attribute is absent.
  std::uint32_t xf_index = 0;
  /// True when the `<c>` element carried a non-empty `s=` attribute,
  /// including an explicit `s="0"`. This distinguishes an explicitly
  /// default-formatted cell from an unstyled storage gap.
  bool has_explicit_xf = false;
};

/// Parses one `<c>` element. `node` must be a valid `<c>` element node;
/// the caller is responsible for checking `node.name() == "c"`.
///
/// `text_storage` is the durable backing-store for any inline-string
/// payload the cell carries. The parser appends the decoded string to
/// the back of `text_storage` and points `ParsedCell::value`'s
/// `string_view` at that entry. The caller MUST use a container with
/// pointer / iterator stability across appends (e.g.
/// `std::deque<std::string>`); using a `std::vector` would invalidate
/// previously stored views.
///
/// Error paths (all surfaced as `kIoSheetCorrupt` with `<c>`-scoped
/// context):
///   * missing `r=` attribute
///   * malformed cell reference (whole-row, whole-col, range, sheet-qualified)
///
/// A cached value Excel cannot read decodes as blank (see `decode_cell_payload`).
Expected<ParsedCell, Error> parse_cell_element(const pugi::xml_node& node, std::deque<std::string>& text_storage);

/// Helper: parses an A1-style reference into 0-based `(row, col)`.
///
/// Examples: `"A1"` -> `(0, 0)`, `"Z9"` -> `(8, 25)`, `"AA1"` -> `(0, 26)`,
/// `"XFD1048576"` -> `(1048575, 16383)`.
///
/// Whole-row (`"1"`), whole-column (`"A"`), range (`"A1:B2"`), and
/// sheet-qualified (`"Sheet1!A1"`) shapes are rejected: this helper is
/// strictly for cell references. Out-of-range coordinates (column past
/// `XFD`, row past `1048576`, or row `0`) are also rejected.
Expected<std::pair<std::uint32_t, std::uint32_t>, Error> parse_a1(std::string_view ref);

/// Parses the corners `a` and `b` (both cell references, see `parse_a1`) into a
/// rectangle normalised so `first <= last` on both axes. Returns false when
/// either corner does not parse.
bool parse_a1_corners(std::string_view a, std::string_view b, MergeRange* out);

/// Parses `A1` (a single-cell rectangle) or `A1:B5` via `parse_a1_corners`.
/// Returns false when either corner does not parse.
bool parse_a1_range(std::string_view ref, MergeRange* out);

/// Advances `*pos` through `sqref` and yields the next whitespace-delimited
/// token; returns false once the input is exhausted.
bool next_sqref_token(std::string_view sqref, std::size_t* pos, std::string_view* token);

/// A `t="b"` `<v>` as Excel reads it: XML whitespace trimmed on both sides,
/// then `1` / `true` / `0` / `false`; nullopt for a value Excel refuses.
std::optional<bool> parse_cell_bool(std::string_view v_text);

/// A `t="n"` `<v>` as Excel reads it: XML whitespace either side, an
/// unsigned decimal (`.5` and `5.` included) with an optional exponent.
/// Overflow of either sign is #NULL!; underflow and subnormals are 0.
/// nullopt for a value Excel refuses (empty, a leading `+`, INF / NaN, hex).
std::optional<Value> parse_cell_number(std::string_view v_text);

/// A stored cell number, from either format: one past the double range (an
/// infinity, or NaN, which has no .xlsx spelling) is #NULL!, as Excel opens an
/// overflowing `<v>`; any other is the number.
Value stored_cell_number(double value);

/// A `t="e"` `<v>` as Excel reads it: an error display name in any ASCII
/// case; nullopt for a value Excel refuses.
std::optional<ErrorCode> parse_cell_error(std::string_view v_text);

/// String-view-only cell-payload decoder, shared between the DOM and
/// SAX read paths. Encodes the type-specific behaviour ("n", "b",
/// "e", "s", "str", "inlineStr", "d") of the OOXML `<c>` payload
/// without requiring a pugixml node.
///
/// Inputs:
///   * `t`                  - the `t=` attribute value, or empty (=> "n")
///   * `v_text`             - text content of `<v>` (entity-decoded)
///   * `value_present`      - true if a `<v>` or `<is>` child existed
///   * `is_inline_string`   - true if the value came from `<is>` rather
///                            than `<v>` (i.e. `t="inlineStr"`)
///   * `text_storage`       - durable backing-store for owned strings
///                            (the same `std::deque<std::string>` the
///                            DOM path uses).
/// Outputs (via `result`):
///   * `value`              - decoded `Value` per the OOXML rules
///   * `is_sst_index`       - true iff `t="s"`; the index is in
///                            `sst_index`
///
/// A payload Excel cannot read decodes as a blank value; an unknown `t`
/// reads as `n`. The decoder does not fail on any payload.
Expected<ParsedCell, Error> decode_cell_payload(std::string_view t, std::string_view v_text, bool value_present,
                                                bool is_inline_string, std::deque<std::string>& text_storage);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_CELL_PARSER_H_
