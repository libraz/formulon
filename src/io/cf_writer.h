//
// Writer for `<conditionalFormatting>` blocks inside an OOXML sheet
// part. Symmetric counterpart of `src/io/cf_reader.{h,cpp}`: feeding
// the bytes produced here back into the reader must reproduce the
// input list of `cf::ConditionalFormat` records.
//
// Coverage parity with the reader:
//   * All 17 `<cfRule type=...>` spellings.
//   * `cellIs` (8 operators), `top10`, `aboveAverage`, `containsText` /
//     `beginsWith` / `endsWith` / `notContainsText` (with the `text`
//     attribute), `timePeriod` (10 buckets).
//   * Visual rule subtrees: `<colorScale>`, `<dataBar>`, `<iconSet>`.
//   * `<color rgb="AARRGGBB">` always emits the alpha byte (writer
//     prefers the canonical 8-hex form).
//   * `<cfvo>` thresholds with `gte` boundary attribute.
//
// A `DataBarSpec` field that the legacy `<dataBar>` element cannot
// express (negative fill / borders / axis position / axis colour /
// solid-vs-gradient) lives only in the Excel 2010+ `x14` extension, in
// two places at once: a link on the rule itself and a payload element at
// worksheet level. This writer emits the link; the payload is built by
// `build_x14_cf_overlay_entries` and merged into the worksheet
// `<extLst>` by `merge_x14_cf_entries` (see `src/io/cf_overlay.h`),
// because that block is a sibling of `<conditionalFormatting>` rather
// than a child. For a rule loaded from an x14-bearing file both halves
// are already present as captured raw XML and are re-emitted verbatim
// instead of being rebuilt.
//
// Design references:
//   * src/io/cf_reader.h (sister reader; canonical grammar)
//   * src/io/cf_overlay.h (worksheet-level overlay reconciliation)

#ifndef FORMULON_IO_CF_WRITER_H_
#define FORMULON_IO_CF_WRITER_H_

#include <cstddef>
#include <string>
#include <string_view>
#include <unordered_set>
#include <vector>

#include "cf/cf_types.h"
#include "excel_profile.h"
#include "styles.h"
#include "utils/error.h"

namespace formulon::parser {
struct ExternalBookIndexer;
}  // namespace formulon::parser

namespace formulon::io {

/// The sheet a list of conditional formats belongs to.
///
/// A rule naming another sheet in a formula or a `cfvo` is written only in the x14 extension, as Excel
/// does: `<x14:cfRule>` with an inline `<x14:dxf>` and `<xm:f>` formulas,
/// whose references to `sheet_name` itself stay unqualified as Excel writes
/// them. A rule without an id gets
/// `cf::x14_rule_id(sheet_index, priority, ...)` for the write only. An empty
/// `sheet_name` places no rule in x14. `dxfs` is the package's
/// `<dxfs>` table; null writes every `<x14:dxf>` empty.
struct CfSheetContext {
  std::string_view sheet_name;
  std::size_t sheet_index = 0;
  const std::vector<DifferentialFormat>* dxfs = nullptr;
  /// The workbook's sheet names, among which a formula's sheet spelling resolves; null compares with `sheet_name`
  /// under the case fold.
  const std::vector<std::string>* sheet_names = nullptr;
};

/// The inverse of `canonical_feature_formula` (cf_reader.h), for writing a
/// CF / DV formula into .xlsx: storage prefixes
/// re-applied, `@` / `#` spelled as the functions Excel stores, each
/// external book named by `indexer`'s `[N]`, a bare sheet that needs quotes
/// quoted, and a LET / LAMBDA name spelled as a call kept for a built-in of
/// `host`. A formula that needs none of that, or does not parse, is
/// returned unchanged.
std::string storage_feature_formula(std::string_view formula, ExcelHost host,
                                    const parser::ExternalBookIndexer* indexer = nullptr);

/// Emits all `<conditionalFormatting>` blocks for one sheet as a single
/// concatenated XML chunk. The output has neither outer XML declaration
/// nor `<worksheet>` wrapper — it is meant to be inlined into
/// `BuildWorksheetXml` between `<sheetData>` and `<tableParts>` (the
/// document-order slot ECMA-376 reserves for CF; see §18.3 of the
/// spec).
///
/// Returns an empty string when `formats` is empty so the caller can
/// concatenate unconditionally without a wrapper element.
///
/// `dxf_count` is the number of `<dxf>` records the model's table holds;
/// every `dxfId` is written as a model index, retained `<extLst>` content
/// verbatim. A rule whose `dxf_id` is not below `dxf_count` names no
/// differential format, so the `dxfId` attribute is omitted
/// rather than written dangling: Excel treats an unresolvable `dxfId`
/// as package corruption and repairs the sheet by discarding *all* of
/// its conditional formatting, which costs far more than the one rule's
/// formatting. The rule itself is still emitted. `indexer` numbers the
/// external books the rule formulas name (see `storage_feature_formula`).
///
/// A rule `sheet` places in the extension is left out; a block all of whose
/// rules it places there is left out entirely.
std::string write_conditional_formattings(const std::vector<cf::ConditionalFormat>& formats, std::size_t dxf_count,
                                          ExcelHost host, const parser::ExternalBookIndexer* indexer = nullptr,
                                          const CfSheetContext& sheet = {});

/// Refuses a colour-scale or icon-set threshold of type AutoMin or AutoMax in `formats`: Excel repairs a workbook
/// carrying one, since those types belong to data bars. Checked before any part is written.
Expected<void, Error> check_cf_thresholds_writable(const std::vector<cf::ConditionalFormat>& formats);

/// Builds the `<x14:conditionalFormatting>` entries that carry the
/// data-bar settings the legacy `<dataBar>` element cannot express, for
/// every rule in `formats` that needs one. Returns the entries
/// concatenated, with no enclosing `<x14:conditionalFormattings>` /
/// `<ext>` / `<extLst>` wrapper — `merge_x14_cf_entries` owns the
/// wrapping, since it also has to fold them into whatever overlay the
/// source file already had.
///
/// Returns an empty string when no rule needs an entry, which is the
/// common case: a rule whose data bar is expressible in the legacy
/// element alone produces no extension bytes, so a file that never had
/// an x14 overlay does not grow one.
///
/// A rule loaded from an x14-bearing file is included here too;
/// `merge_x14_cf_entries` reconciles it with the captured original, which
/// this writer does not see. `indexer` numbers external books as in
/// `storage_feature_formula`.
///
/// A rule `sheet` places in the extension is written whole here, one
/// `<x14:conditionalFormatting>` per rule; an id minted for it avoids every
/// model id and `reserved_ids`.
std::string build_x14_cf_overlay_entries(const std::vector<cf::ConditionalFormat>& formats, ExcelHost host,
                                         const parser::ExternalBookIndexer* indexer = nullptr,
                                         const CfSheetContext& sheet = {},
                                         const std::unordered_set<std::string>& reserved_ids = {});

/// True when `bar` carries a setting the legacy data-bar record has no
/// field for, or a length of 0 or 100, so the rule needs an x14
/// counterpart, as Excel saves it.
bool data_bar_needs_x14(const cf::DataBarSpec& bar);

/// Gives each rule of `formats` that needs an x14 counterpart (a data bar by `data_bar_needs_x14`, an icon set
/// with custom icons) and has no id one, `cf::x14_rule_id(sheet_index, priority, ...)`, distinct
/// from every id in `formats` and `reserved`, so a save can link it as
/// Excel does. Run on a save's copy of the rules.
void assign_x14_link_ids(std::vector<cf::ConditionalFormat>& formats, std::size_t sheet_index,
                         const std::unordered_set<std::string>& reserved);

/// `bar`'s `<x14:dataBar>` element, as `build_x14_cf_overlay_entries`
/// writes it, with its external books spelled by name: only its attributes
/// and colours are meant to be read.
std::string build_x14_data_bar_element(const cf::DataBarSpec& bar, ExcelHost host);

/// `icon_set`'s `<x14:iconSet>` element (custom icons included), as
/// `build_x14_cf_overlay_entries` emits it.
std::string build_x14_icon_set_element(const cf::IconSetSpec& icon_set, ExcelHost host,
                                       const parser::ExternalBookIndexer* indexer);

}  // namespace formulon::io

#endif  // FORMULON_IO_CF_WRITER_H_
