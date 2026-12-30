//
// Coordinate rewriting inside a sheet's retained `.xlsb` tail records for
// row / column structural edits -- the binary counterpart of
// `io/ext_lst_refs.h`.
//
// The future records that carry cell coordinates the model does not own
// share one header: u32 flags (0x02
// range list, 0x04 formula list), then the range list (u32 count; per range
// u32 flags and an Sqrfx), then the formula list (u32 count; per formula
// u32 flags, `cce`, `cb`, `rgce`, `rgcb`). Ranges live on
// BrtBeginConditionalFormatting14 (1046), BrtSparkline (1043) and BrtDVal14
// (1053); formulas on BrtSparkline, BrtBeginCFRule14 (1048), BrtCFVO14 (1050)
// and BrtDVal14. The legacy BrtDVal, BrtBeginConditionalFormatting,
// BrtBeginCFRule and BrtCFVO hold theirs after fixed fields, a formula as
// `cce`, `rgce`, `cb`, `rgcb`. The PtgRefN / PtgAreaN of a CF or validation
// formula are relative to the top-left of its block's or its own range.
// Records of any other shape are left as they are.

#ifndef FORMULON_IO_XLSB_TAIL_REFS_H_
#define FORMULON_IO_XLSB_TAIL_REFS_H_

#include <vector>

#include "cf/cf_types.h"
#include "io/ext_lst_refs.h"
#include "io/worksheet_child_refs.h"
#include "io/xlsb/rgce_walk.h"
#include "parser/ast_shift.h"
#include "sheet_passthrough.h"
#include "utils/function_ref.h"

namespace formulon::io::xlsb {

/// Edits the sqref of a retained legacy CF block; `kinds` is the block as `read_cf_block_kinds` reads it, without
/// ranges.
using CfBlockSqrefRemap = FunctionRef<void(std::vector<MergeRange>&, const cf::ConditionalFormat& kinds)>;

/// Maps the ranges of every retained sparkline through `remap`, of every x14
/// CF block through `cf_remap`, given its rules, of every legacy CF block
/// through `cf_block_remap`, and of every validation, legacy or x14, through
/// `dv_remap`. A legacy CF block with a rule of an unsupported kind goes
/// through `cf_remap` as one x14 rule of no known kind. An emptied range drops
/// its block, sparkline or validation (with its revision uid), then a
/// sparkline group left without sparklines, then a container left empty; a
/// validation container's record count follows.
void remap_tail_sqrefs(XlsbSheetTail& tail, SqrefRemap remap, CfSqrefRemap cf_remap, CfBlockSqrefRemap cf_block_remap,
                       SqrefRemap dv_remap);

/// Moves the coordinates of the other retained records that name cells for
/// `edit`: the AutoFilter block and the manual breaks by the rules the model
/// applies to its own copies (`shift_auto_filter`, the break shift), and the
/// records behind the children `remap_worksheet_children` covers --
/// BrtRangeProtection, the scenario and sort-state blocks, BrtCellWatch,
/// BrtCellIgnoreEC and a range-sourced web-publish item -- by its rules.
/// What an edit empties is dropped with its container. Under a band edit only
/// what lies inside the band moves, and the breaks stay.
void remap_tail_child_refs(XlsbSheetTail& tail, const StructuralEdit& edit);

/// Maps every reference in the retained sparkline, CF rule, CF threshold and
/// validation formulas, legacy or x14, through `transform`, naming 3-D sheets through
/// `tail.extern_sheets` and re-anchoring relative ones to their block's
/// or validation's moved range, or with `anchor_moves` to where the top-left
/// cell of that range lands, for a transform that moves cells inside ranges
/// that stay. A reference the transform removes becomes the error form of
/// the same Ptg, as a cell formula's does. A formula holding a token this
/// walk cannot step over is left as it is.
void remap_tail_formulas(XlsbSheetTail& tail, const parser::RefTransform& transform, bool anchor_moves);

/// Appends the copies `clone` describes after each retained BrtSparkline
/// hosted next to an inserted band, translating the source formula as the
/// `.xlsx` path does. A sparkline whose formula this walk cannot translate is
/// not copied.
void clone_tail_sparklines(XlsbSheetTail& tail, const SparklineClone& clone);

}  // namespace formulon::io::xlsb

#endif  // FORMULON_IO_XLSB_TAIL_REFS_H_
