//
// Coordinate rewriting inside a raw worksheet `<extLst>` for row / column
// structural edits.
//
// The extension payload is retained verbatim, but its `<xm:sqref>` and
// `<xm:f>` elements name cells: the x14 conditional-format ranges, each
// sparkline's location and source, the x14 data-validation ranges. Excel
// moves them with the edit (Windows Excel 365: an x14 CF
// `xm:sqref` mirrors the legacy union sqref and moves with it, a sparkline's
// `xm:f` and `xm:sqref` move like ordinary references), so these helpers
// let the structural-edit pass apply the same mapping the modelled
// structures use. Only those two element kinds are touched; everything
// else keeps its bytes, and an extension nothing changed is not
// re-serialised.

#ifndef FORMULON_IO_EXT_LST_REFS_H_
#define FORMULON_IO_EXT_LST_REFS_H_

#include <cstddef>
#include <cstdint>
#include <functional>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "cf/cf_types.h"
#include "parser/ast_shift.h"
#include "sheet.h"

namespace formulon::io {

/// Edits one sqref's rectangles in place; leaving it empty removes the
/// element that owns the sqref.
using SqrefRemap = std::function<void(std::vector<MergeRange>&)>;

/// The order class of one x14 conditional-format rule, read from its own markup.
enum class X14CfRuleClass : std::uint8_t {
  kFormulaIconSet,  ///< Icon set with at least one formula threshold.
  kOther,           ///< Every other rule kind.
};

/// One x14 rule of a conditional format: its `id` (empty when it has none), its order class, and whether a cell
/// delete on the range's far line splits the range for it (`cf::far_edge_edit_splits_rule` read from the markup).
struct X14CfRuleRef {
  std::string id;
  X14CfRuleClass rule_class = X14CfRuleClass::kOther;
  bool far_edge_splits = true;
};

/// The order class of a rule of `type`; `formula_cfvo` tells whether an icon set has a formula threshold.
X14CfRuleClass x14_cf_rule_class(cf::RuleType type, bool formula_cfvo) noexcept;

/// Edits the sqref of an x14 conditional format; `rules` are the x14 rules of the format that owns the sqref,
/// in document order.
using CfSqrefRemap = std::function<void(std::vector<MergeRange>&, const std::vector<X14CfRuleRef>& rules)>;

/// Returns the rewritten text of one formula (no leading `=`), or nothing
/// when it is unchanged.
using FormulaRemap = std::function<std::optional<std::string>(std::string_view)>;

/// Maps the text of every `<xm:f>` in `xml` through `remap`. Returns true
/// when `xml` changed.
bool remap_ext_lst_formulas(std::string& xml, const FormulaRemap& remap);

/// Returns the rewritten text of one formula (no leading `=`) of the x14
/// conditional format or data validation whose ranges are `sqref`, or nothing
/// when it is unchanged.
using RuleFormulaRemap =
    std::function<std::optional<std::string>(const std::vector<MergeRange>& sqref, std::string_view)>;

/// Maps the text of every `<xm:f>` in `xml` exactly once. One inside an
/// `<x14:conditionalFormatting>` (a rule's own formula and the formula of each
/// of its `<x14:cfvo>` thresholds) or an `<x14:dataValidation>` goes through
/// `rule_remap` with that element's `<xm:sqref>` as it reads now; every other
/// one (a sparkline source, or a formula whose element's sqref does not parse)
/// through `other_remap`. Returns true when `xml` changed.
bool remap_ext_lst_rule_formulas(std::string& xml, const RuleFormulaRemap& rule_remap, const FormulaRemap& other_remap);

/// The sparklines an insert copies: those hosted in row (or, with `row_axis`
/// false, column) `source`, the cell next to the inserted band. The k-th of
/// `count` copies is hosted k rows (columns) further on, with its source
/// translated by the same distance.
struct SparklineClone {
  bool row_axis = true;
  std::uint32_t source = 0;
  std::uint32_t count = 0;

  /// Whether a sparkline hosted at `host` is one to copy.
  bool hosted(const MergeRange& host) const {
    return row_axis ? host.first_row == source && host.last_row == source
                    : host.first_col == source && host.last_col == source;
  }

  /// `host` moved `step` rows (columns) on, or nothing past the sheet edge.
  std::optional<MergeRange> host_at(MergeRange host, std::uint32_t step) const {
    (row_axis ? host.first_row : host.first_col) += step;
    (row_axis ? host.last_row : host.last_col) += step;
    if ((row_axis ? host.last_row : host.last_col) >= a1::axis_extent(row_axis)) {
      return std::nullopt;
    }
    return host;
  }
};

/// Copy of a formula `steps` rows or columns further on. `$`-absolute
/// coordinates move too; only a whole-column (whole-row) reference stays put
/// on the axis it spans.
class TranslateTransform final : public parser::RefTransform {
 public:
  TranslateTransform(bool row_axis, std::uint32_t steps) noexcept : row_axis_(row_axis), steps_(steps) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override {
    parser::Reference out = ref;
    std::uint32_t& coord = row_axis_ ? out.row : out.col;
    const bool spans_axis = row_axis_ ? ref.is_full_col : ref.is_full_row;
    if (!spans_axis) {
      coord += steps_;
      if (coord >= a1::axis_extent(row_axis_)) {
        return std::nullopt;
      }
    }
    return out;
  }

 private:
  bool row_axis_;
  std::uint32_t steps_;
};

/// Returns the text of one formula translated through `transform`, or
/// nothing when it is unchanged or cannot be translated.
using FormulaTranslate = std::optional<std::string> (*)(std::string_view, const parser::RefTransform&);

/// Maps every `<xm:sqref>` in `xml` through `remap`. An emptied sqref
/// removes its owner -- the `<x14:sparkline>` (and its group once no
/// sparkline is left), the `<x14:conditionalFormatting>`, or whatever
/// other element holds it -- and any container that leaves empty; a
/// container's `count` attribute is kept in step. An sqref that does not
/// parse is left alone. When `clone` is given, the same pass then appends
/// each sparkline copy it describes, its source translated with `translate`
/// (required in that case). Each sparkline group removed appends its
/// position to a non-null `removed_groups`, counted in the list as it stood
/// just before that removal. A non-null `cf_remap` maps the sqref of each
/// `<x14:conditionalFormatting>` instead of `remap`, given its rules so it
/// can follow the linked legacy format's order or the order their own kinds take; a non-null `dv_remap` does the
/// same for each `<x14:dataValidation>`. Returns true when `xml` changed.
bool remap_ext_lst_sqrefs(std::string& xml, const SqrefRemap& remap, const SparklineClone* clone = nullptr,
                          FormulaTranslate translate = nullptr, std::vector<std::size_t>* removed_groups = nullptr,
                          const CfSqrefRemap* cf_remap = nullptr, const SqrefRemap* dv_remap = nullptr);

}  // namespace formulon::io

#endif  // FORMULON_IO_EXT_LST_REFS_H_
