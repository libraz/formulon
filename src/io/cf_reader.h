//
// Reader for `<conditionalFormatting>` blocks inside an OOXML sheet
// (`xl/worksheets/sheet*.xml`). Walks the worksheet DOM and decodes
// every CF block into `cf::ConditionalFormat` records. Consults the
// worksheet-level `<extLst><ext><x14:conditionalFormattings>` overlay
// (Excel 2010+) for `dataBar` and `iconSet` rules: negative-fill / negative-
// border / axis colour+position / gradient-vs-solid have no
// representation in the legacy `<dataBar>` schema and are only ever
// expressed there, cross-referenced to the legacy `<cfRule id="...">`
// GUID. Other x14 settings (data-bar exponential scaling beyond what's
// modelled here) are not consulted. The x14 `iconSet` of a linked icon-set
// rule supplies its custom icons. A rule stored in the extension alone is
// read whole (see `read_conditional_formats`).
//
// Design references:
//   * src/io/pivot_table_reader.h (sister reader, similar style)

#ifndef FORMULON_IO_CF_READER_H_
#define FORMULON_IO_CF_READER_H_

#include <cstddef>
#include <string>
#include <string_view>
#include <vector>

#include "cf/cf_types.h"
#include "io/package_diagnostics.h"
#include "pugixml.hpp"
#include "styles.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "workbook.h"

namespace formulon::io {

/// Walks a `<worksheet>` node and returns every `<conditionalFormatting>`
/// block parsed into a `cf::ConditionalFormat`. Returns an empty vector
/// when the sheet has no CF blocks.
///
/// Behaviour:
///   * `<conditionalFormatting sqref="A1:A10 D5:D15" pivot="0">` —
///     `sqref` is split on whitespace and each token decoded into a
///     `CFCellRange`. Absolute markers (`$A$1:$A$10`) are accepted.
///     Column letters must be upper case in every token shape — cell
///     (`A1:A10`), whole-column (`A:A`) and whole-row (`1:3`) alike —
///     matching what Excel emits. `pivot="1"` sets `pivot_scope`.
///   * A block with a missing / empty / unparseable `sqref` is skipped
///     with a WARN diagnostic and load continues — CF is a presentation
///     overlay and one bad block must not reject the workbook.
///   * `<cfRule type="..." priority="N" stopIfTrue="..." dxfId="...">`
///     attributes feed the corresponding `CFRule` fields. Unknown
///     `type` attributes fold the rule to `Expression` and continue
///     (forward-compat with future Excel additions); the `formula1` is
///     captured if present.
///   * `<formula>` children populate `formula1` / `formula2` in
///     document order; the leading `=` is stripped if present.
///   * `<colorScale>`, `<dataBar>`, `<iconSet>` children populate the
///     respective payload optionals. `<cfvo>` thresholds and `<color
///     rgb="...">` entries are walked in document order.
///   * Visual rule subtree errors fold to defaults (no hard fail) so a
///     malformed colour scale does not reject the entire sheet.
///
/// This reader does not return `kIoSheetCorrupt` for CF-local problems:
/// malformed blocks are skipped, never fatal.
///
/// Each skipped block bumps `diagnostics->skipped_feature_count` when
/// `diagnostics` is non-NULL, so a caller that never reads the structured
/// log still learns the load was lossy. Passing NULL discards the count.
///
/// An `<x14:cfRule>` Excel stores in the extension alone -- it carries a
/// `priority` and no legacy `<cfRule>` links to it, as for a rule naming
/// another sheet or a custom icon set -- is read into a block of its own
/// when the model can hold its type. Its
/// inline `<x14:dxf>` is matched against `dxfs` (the package's `<dxfs>`
/// table) and appended when no equal entry exists; a NULL `dxfs` drops the
/// formatting. Its id is read upper case, and two such rules sharing an id
/// are both read. The caller removes these rules from the captured
/// extension (`strip_x14_cf_rules`) by the positions `adopted_x14` receives.
Expected<std::vector<cf::ConditionalFormat>, Error> read_conditional_formats(
    const pugi::xml_node& worksheet, ReadDiagnostics* diagnostics = nullptr,
    std::vector<DifferentialFormat>* dxfs = nullptr, std::vector<std::size_t>* adopted_x14 = nullptr);

/// Disengages every `CFRule::dxf_id` in `formats` that does not address an
/// entry of a `dxf_count`-sized `<dxfs>` table.
///
/// The attribute is read verbatim, so a third-party writer's stale index
/// -- or a `dxfId="-1"`, which arrives as `0xFFFFFFFF` -- reaches the
/// model naming a record that is not there. Callers are entitled to
/// assume a stored index resolves: that is the same promise
/// `normalize_style_indices` keeps for the `<xf>` tables, and without it a
/// workbook that loaded cleanly hands out a `dxf_id` its own styles getter
/// then rejects.
///
/// Unlike an `<xf>` index this disengages rather than clamping to record
/// 0. A CF rule with no `dxfId` is an ordinary, meaningful state (every
/// data-bar, colour-scale and icon-set rule is one), whereas record 0 is
/// a formatting choice the author never made. `dxf_count` of 0 therefore
/// disengages every rule rather than being a special case.
///
/// The styles table has to be loaded before this runs; the OOXML reader
/// sequences it that way.
void normalize_cf_dxf_ids(std::vector<cf::ConditionalFormat>& formats, std::size_t dxf_count);

/// A CF / DV formula as the model holds it: the formula-bar spelling, with
/// Excel's storage prefixes stripped from the names it knows and
/// `_xlfn.SINGLE(x)` / `_xlfn.ANCHORARRAY(x)` shown as `@x` / `x#`, the same
/// canonical form cell and defined-name formulas take on load.
std::string canonical_feature_formula(std::string_view stored);

/// Passes every conditional-format (rule and `cfvo`) and data-validation
/// formula of every sheet through `Workbook::ingest_stored_formula`, once the
/// workbook's external links are loaded, so their `[N]` link indexes read
/// back as book names and every book they name has a link. `source` is
/// `kEntered` for `.xlsx` text and `kRendered` for `.xlsb` Ptg renderings;
/// `host` as `ingest_stored_formula`'s.
void ingest_feature_formulas(Workbook& wb, Workbook::FormulaSource source, ExcelHost host = ExcelHost::kWin365);

/// Folds an `<x14:dataBar>` element onto a data bar decoded from its
/// legacy `<dataBar>`: the settings only the extension carries (negative
/// fill and border, border, axis position and colour, gradient, bar
/// lengths). Attributes and colours the element omits leave `out`
/// unchanged, except the lengths: those become the element's own, an absent
/// one 10/90 (`cf::settle_data_bar_lengths` weighs them against the legacy
/// element's).
void apply_x14_data_bar_overlay(const pugi::xml_node& x14_bar, cf::DataBarSpec* out);

/// The threshold an `<x14:cfvo>` element states; its value is an `<xm:f>` child.
cf::CfValueObject read_x14_cfvo(const pugi::xml_node& x14_cfvo);

/// The per-level `<x14:cfIcon>` children of an `<x14:iconSet>` element, in
/// document order; empty for a null node or one without them.
std::vector<cf::CfIcon> read_x14_icon_set_icons(const pugi::xml_node& x14_icon_set);

/// True when the model can hold the `<x14:cfRule>` `rule` as a payload the
/// overlay reconciliation tracks: a data bar, or an icon set over one of the
/// modelled base sets. A 3Stars / 3Triangles / 5Boxes icon set never enters
/// the model and stays in the extension as read; a formula rule stored there
/// alone enters it and leaves the extension on load.
bool x14_cf_rule_model_can_hold(const pugi::xml_node& rule);

}  // namespace formulon::io

#endif  // FORMULON_IO_CF_READER_H_
