//
// Streaming SAX-style scanner for `xl/worksheets/sheet*.xml`.
//
// The default OOXML reader path (`io::read_sheet_data`) fully parses each
// sheet through pugixml, producing a DOM proportional in memory to the
// number of cells. For very large sheets (1M+ cells) the DOM cost
// dominates total memory; this scanner delivers the same `(row, col, t,
// s, formula, value, is_inline_string)` records via callbacks instead so
// the consumer can emit cells directly without retaining the tree.
//
// Recognised vocabulary (deliberately narrow):
//   * `<sheetData>`              - opens/closes the cell stream
//   * `<row r="N" ...>`          - row boundary; `r` decoded to 1-based
//   * `<c r="A1" t="..." s="...">` ... `</c>` (or self-closing)
//   * `<f>...</f>`               - formula text inside a `<c>`
//   * `<v>...</v>`               - cached value inside a `<c>`
//   * `<is><t>...</t></is>`      - inline-string body inside a `<c>`
// Every other element (extLst, mergeCells, hyperlinks, conditionalFormatting,
// dataValidations, dimension, sheetViews, cols, ...) is skipped in
// O(content) time without decoding children.
//
// XML entity references are decoded in semantic PCDATA and attribute values
// (`&amp; &lt; &gt; &quot; &apos;`, decimal character references, and
// lowercase-`x` hexadecimal character references). Unknown / malformed
// references pass through verbatim for compatibility with the historical
// scanner. Literal CR/CRLF in PCDATA becomes LF; literal TAB/LF/CR in
// attributes becomes one space (CRLF is one space), matching pugixml's
// `parse_default` conversion rules. Character-reference whitespace is not
// normalized. Values that need no decoding or normalization remain
// zero-copy views into the input buffer.
//
// Character data may be interrupted by non-element markup wherever XML
// permits it. A comment or processing instruction forms no node under
// `parse_default`, a CDATA section and a child element each form one, and
// an element's text is its first character-data node — so the scanner
// reports the same single run pugixml would expose, with a CDATA run
// end-of-line-normalized but never entity-decoded.
//
// Element names are matched by namespace: a part that spells SpreadsheetML
// or another namespace under a non-canonical prefix is read as the DOM path
// reads it after `canonicalize_namespace_prefixes`, decided by the same
// prefix table. A part in Excel's own spelling never consults it.
//
// On a malformed stream the scanner returns `kIoXmlParse` with an
// indicative offset / message; it never throws and never reads past the
// supplied buffer. Only input pugixml itself rejects is reported that
// way: the scanner is the alternate reader for the same bytes, so it may
// not turn a document the DOM path loads into a load failure.

#ifndef FORMULON_IO_SAX_XML_READER_H_
#define FORMULON_IO_SAX_XML_READER_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "io/zip_reader.h"
#include "phonetic.h"
#include "text_run.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace io {

/// Decoded record for a single `<c>` element. Text and semantic attribute
/// fields are `string_view`s into either the input buffer (when no entity
/// decoding or XML normalization was needed) or per-scan scratch storage.
/// The views remain valid only for the duration of the `on_cell` callback.
struct CellRecord {
  /// 0-based row index, decoded from the enclosing `<row r="N">`.
  std::uint32_t row = 0;
  /// 0-based column index, decoded from the cell's `r="A1"` attribute.
  std::uint32_t col = 0;
  /// Decoded `t=` attribute value, e.g. `"n"`, `"s"`, `"b"`, `"e"`,
  /// `"str"`, `"inlineStr"`. Empty when the cell omits `t=` (default =
  /// number).
  std::string_view t;
  /// Decoded `s=` attribute value (style index). Empty when absent.
  std::string_view s;
  /// Decoded `cm=` attribute value (1-based cell-metadata index, e.g. the
  /// dynamic-array entry). Empty when absent.
  std::string_view cm;
  /// `<f>` body, with leading `=` stripped if present. Empty when no
  /// `<f>` child existed, and also empty for a shared-formula follower
  /// (`<f t="shared" si="N"/>`), whose body lives on the group master.
  std::string_view formula;
  /// Decoded `<f>` element's `t=` attribute (`"shared"`, `"array"`,
  /// `"dataTable"`), or empty when the `<f>` has no `t=` (a plain formula)
  /// or no `<f>` child exists.
  std::string_view f_t;
  /// Whether the cell has an `<f>` child, a body or not.
  bool has_formula = false;
  /// Decoded `<f>` element's `si=` (shared-formula group index), or empty.
  std::string_view f_si;
  /// Decoded `<f>` element's `ref=` (shared-formula master range), or empty.
  std::string_view f_ref;
  /// Decoded `<f>` element's `ca=` (calculate on open), or empty.
  std::string_view f_ca;
  /// Decoded `<f t="dataTable">` attributes `r1`, `r2`, `dt2D`, `dtr`, `del1`,
  /// `del2`, `aca`; empty when absent or for any other `<f>`.
  std::string_view f_r1, f_r2, f_dt2d, f_dtr, f_del1, f_del2, f_aca;
  /// Decoded text content of the cell:
  ///   * For `t="inlineStr"`: concatenation of all `<is><t>` and
  ///     `<is><r><t>` text nodes (their fonts are in `format_runs`). Any
  ///     `<is><rPh><t>` payloads are excluded — they are surfaced
  ///     separately via `phonetic`. The `is_inline_string` flag is
  ///     set in this branch.
  ///   * Otherwise: text content of `<v>` (entity-decoded and PCDATA-
  ///     normalized). Empty when
  ///     no `<v>` was present.
  std::string_view value;
  /// True iff the cell has a `<v>` child, an empty or self-closing one included.
  bool has_value_element = false;
  /// True iff the value came from `<is>...</is>` (i.e. `t="inlineStr"`).
  bool is_inline_string = false;
  /// One run per `<is><rPh>` block, in document order, each carrying the
  /// surface-text span its kana covers. Null when the cell has no inline
  /// phonetic annotation. SST-referenced cells (`t="s"`) carry their
  /// phonetic through the SST resolution pass instead and leave this
  /// field null. The pointee lives in the reader's per-cell scratch and
  /// is valid only for the duration of the `on_cell` callback, matching
  /// the lifetime of every `string_view` above.
  const std::vector<PhoneticRun>* phonetic = nullptr;
  /// The `<phoneticPr>` block that came with those runs. Only meaningful
  /// when `phonetic` points at a non-empty vector.
  PhoneticProperties phonetic_props;
  /// True when `phonetic_props` came from an explicit `<phoneticPr>`.
  bool phonetic_pr_present = false;
  /// The formatted runs of the `<is>`, as `read_item_runs` gives them; null without an `<is>`. Lives as `phonetic`.
  const std::vector<TextRun>* format_runs = nullptr;
  /// Decoded `ph=` attribute of the `<c>`, or empty.
  std::string_view ph;
  /// Decoded `vm=` attribute (1-based value-metadata index of a rich value),
  /// or empty.
  std::string_view vm;
};

/// One `<row>` element's opening attributes, surfaced to `on_row_start`
/// so the streaming path can recover per-row overrides (height / hidden /
/// custom-height / outline) the DOM path reads off `<row>`. Attribute views
/// are decoded and XML-normalized; they alias either the input buffer or
/// distinct per-row scratch storage and are valid only for the callback's
/// duration. Each is empty when the attribute is absent. `row_1based` is the
/// decoded `r="N"` value, and 0 when the attribute is absent or outside the
/// non-negative-integer lexical space — the same "no usable row number"
/// signal the DOM path produces for those inputs.
struct RowRecord {
  std::uint32_t row_1based = 0;
  std::string_view ht;             ///< Decoded `ht=` (row height in points).
  std::string_view hidden;         ///< Decoded `hidden=` (XSD boolean).
  std::string_view custom_height;  ///< Decoded `customHeight=` (XSD boolean).
  std::string_view outline_level;  ///< Decoded `outlineLevel=` (0..7).
  std::string_view custom_format;  ///< Decoded `customFormat=` (XSD boolean).
  std::string_view style;          ///< Decoded `s=` (row style xf index).
  std::string_view ph;             ///< Decoded `ph=` (XSD boolean, show phonetic).
  std::string_view collapsed;      ///< Decoded `collapsed=` (XSD boolean).
  std::string_view thick_top;      ///< Decoded `thickTop=` (XSD boolean).
  std::string_view thick_bottom;   ///< Decoded `thickBot=` (XSD boolean).
};

/// Callback bundle handed to `scan_sheet_data`. Each callback returns
/// `Expected<void, Error>`; a non-OK return aborts the scan and the
/// scanner forwards the error to its caller verbatim.
///
/// The callback shape is a raw function pointer plus a `user_data`
/// pointer rather than `std::function` — this keeps the WASM binary
/// small (`std::function` pulls in extensive template instantiation
/// for every distinct lambda type) and matches the project's
/// "thin-vtable, no heap allocation in dispatch glue" style. Set a
/// pointer to `nullptr` to disable that callback.
struct SheetSaxCallbacks {
  /// User-supplied state. Forwarded as the first argument to every
  /// callback. The scanner does not interpret this pointer.
  void* user_data = nullptr;
  /// Invoked when a `<row>` opens, carrying the row's opening attributes
  /// (index plus any height / hidden / custom-height / outline overrides) so
  /// the consumer can reproduce the per-row layout the DOM path reads.
  Expected<void, Error> (*on_row_start)(void* user_data, const RowRecord& row) = nullptr;
  /// Invoked when the matching `</row>` closes (or when the row was
  /// self-closed).
  Expected<void, Error> (*on_row_end)(void* user_data, std::uint32_t row_1based) = nullptr;
  /// Invoked once per `<c>` element. The record's text views are
  /// valid only for the duration of this callback.
  Expected<void, Error> (*on_cell)(void* user_data, const CellRecord& cell) = nullptr;
  /// Invoked for a `<sheetFormatPr>` ahead of `<sheetData>`, with its raw
  /// attribute text, so row visibility can follow its `zeroHeight`.
  Expected<void, Error> (*on_sheet_format)(void* user_data, std::string_view raw_attrs) = nullptr;
};

/// Byte offsets of the first `<sheetData>`'s children: from just past its
/// open tag to the `<` of its close tag. Both are zero when the sheet has
/// no `<sheetData>` with children.
struct SheetDataSpan {
  std::size_t children_begin = 0;
  std::size_t children_end = 0;
};

/// Streams the `<sheetData>` content of a worksheet XML buffer through
/// the supplied callbacks.
///
/// The scanner reads the buffer once, in order, without retaining a
/// DOM. Memory usage is O(longest decoded text node) plus the
/// callbacks' own state.
///
/// Returns `kIoXmlParse` when the input is malformed (unterminated tag,
/// unbalanced `<c>` / `<row>`, oversized cell reference). The error
/// payload's `context` field carries the byte offset where the failure
/// was detected. `sheet_data`, when given, receives the `<sheetData>` span.
Expected<void, Error> scan_sheet_data(ByteSpan xml, const SheetSaxCallbacks& callbacks,
                                      SheetDataSpan* sheet_data = nullptr);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_SAX_XML_READER_H_
