//
// MS-XLSB (.xlsb) package reader.
//
// The XLSB package envelope is identical to .xlsx: a ZIP archive with
// `[Content_Types].xml`, `_rels/.rels`, `xl/_rels/workbook.xml.rels`
// (XML even in XLSB), plus a parallel set of binary parts —
// `xl/workbook.bin`, `xl/worksheets/sheet*.bin`, `xl/sharedStrings.bin`.
// The reader:
//
//   * walks the same XML rels/content-types parts as the OOXML reader;
//   * decodes `xl/workbook.bin` for the sheet-bundle list;
//   * decodes each `xl/worksheets/sheet*.bin` for cell data
//     (BrtCellRk / BrtCellReal / BrtCellBool / BrtCellSt /
//      BrtCellIsst / BrtCellBlank / BrtCellError / BrtFmlaNum /
//      BrtFmlaString / BrtFmlaBool / BrtFmlaError);
//   * decodes `xl/sharedStrings.bin` (BrtSSTItem entries) into the
//     workbook-lifetime `text_storage` deque.
//
// Formulas are decoded through a full `Ptg → AST → Excel-formula-text`
// pipeline (`io/xlsb/ptg_reader.h`'s `decode_ptgs` plus
// `parser::format_formula`; see `DecodeFormulaText` in sheet_reader.cpp).
// When a Ptg stream uses a token outside the supported set, the reader
// logs a structured warning and leaves the cell's formula text empty so
// the already-decoded cached value is preserved instead of a fabricated
// formula that would recalc to `#NAME?`.
//
// A worksheet part is consumed whole, so package-level passthrough cannot
// rescue what its records carry. Every record therefore resolves to one of
// four outcomes: decoded into the model, retained verbatim in
// `Sheet::xlsb_tail()`, left to the writer to re-derive, or counted in
// `XlsbReadResult::dropped_record_count` and logged. Retention is available
// for the worksheet tail only -- the writer re-derives the whole prefix and
// has no position to splice foreign bytes into -- so a prefix record has to
// be decoded to survive, and is counted when it is not.
//
// Parts the reader does not model use the same passthrough contract as the
// OOXML reader. Override-listed parts retain their explicit content type;
// parts resolved through a `<Default>` entry carry an empty
// `PassthroughPart::content_type`, while the workbook retains the source
// default registry in `Workbook::default_content_types()`.

#ifndef FORMULON_IO_XLSB_READER_H_
#define FORMULON_IO_XLSB_READER_H_

#include <cstdint>
#include <vector>

#include "io/read_options.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {

/// Result of `read_xlsb`: a constructed (but not recalc'd) Workbook
/// plus a list of binary parts the reader did not consume. Mirrors
/// `OoxmlReadResult` so callers can treat both flows symmetrically.
///
/// Text payloads (BrtCellSt inline strings, BrtSSTItem entries) are
/// interned into the workbook itself
/// (`Workbook::mutable_text_storage()`) so that `Value::text` views
/// remain valid for the workbook's lifetime — even after the
/// `XlsbReadResult` is destroyed and the workbook is moved out. Earlier
/// slices stored the deque on this struct, which caused a use-after-free
/// when callers wrote
/// `Workbook wb = std::move(read_xlsb(...).value().workbook);` — the
/// result (and its deque) went out of scope at the end of the
/// statement while text views were still aliasing it.
///
/// `cells_read` is an audit counter: every cell record successfully
/// decoded into the workbook (literal or formula) bumps it once.
/// `undecoded_*` counters record lossy recovery from Ptg streams outside
/// the supported vocabulary; their cached values remain available but a
/// caller can now detect the missing formulas without parsing log output.
///
/// Passthrough parts are owned solely by the workbook
/// (`Workbook::passthrough_parts()`), for the reason spelled out on
/// `OoxmlReadResult`: mirroring them here would double the resident cost
/// of every unmodelled binary the package embeds.
struct XlsbReadResult {
  Workbook workbook;
  std::uint32_t cells_read = 0;
  std::uint32_t undecoded_formula_count = 0;
  std::uint32_t undecoded_defined_name_count = 0;
  /// Package entries whose content type could not be resolved by either an
  /// Override or a Default registration. Such entries are dropped because
  /// they cannot be emitted safely; a non-zero count means the load was
  /// lossy.
  std::uint32_t dropped_part_count = 0;
  /// Worksheet records this load could not carry: neither decoded into the
  /// model nor retained verbatim for re-emission. A record decoded only in
  /// part counts once, so the residue is visible rather than implied.
  ///
  /// This is the counted half of the reader's standing contract that no
  /// source record is discarded silently -- a record is decoded, retained,
  /// re-derived by the writer, or counted here and logged under
  /// `xlsb.record.dropped`. A non-zero count is normal for a file Excel
  /// wrote: worksheet selection state, for one, has no model field and no
  /// slot in the emitted sheet prefix.
  std::uint32_t dropped_record_count = 0;
  /// Content dropped on load in the sense of `ReadDiagnostics::skipped_feature_count`:
  /// one per table column whose header dxf or header cell style was dropped,
  /// one per sparkline group, protected range, sheet view, default-format and
  /// data-table record that did not decode.
  std::uint32_t skipped_feature_count = 0;
};

/// Reads a `.xlsb` package from in-memory bytes.
///
/// Returns:
///   * `kIoZipCorrupt`         — archive-level miniz failure.
///   * `kSecurityResourceLimit` — cumulative decompression exceeds the
///                                per-open 256 MiB budget.
///   * `kIoXmlParse`           — malformed `[Content_Types].xml`,
///                                `_rels/.rels`, or
///                                `xl/_rels/workbook.xml.rels`.
///   * `kIoRelationshipBroken` — required relationship missing.
///   * `kIoContentTypeInvalid` — required content type missing.
///   * `kIoXlsbRecordTruncated`/`kIoXlsbCorrupt` — record-stream
///                                                    decoding failure.
///
/// `options.profile`, when set, is assigned to the workbook after parsing and
/// dirties nothing; sheet names are validated under the load's default host.
Expected<XlsbReadResult, Error> read_xlsb(ByteSpan bytes, const ReadOptions& options = {});

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_READER_H_
