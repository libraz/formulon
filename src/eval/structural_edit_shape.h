// Which formulas, names and tables a row/column edit reshapes, judged from their parsed references before the
// edit. The recalc engine re-keys everything else in place by the cell rule (`shift_cell`), so a formula whose
// references do not all move by that rule has to register again. Every test here may over-report (a lost
// saving) but never under-report (a stale dependency).

#ifndef FORMULON_EVAL_STRUCTURAL_EDIT_SHAPE_H_
#define FORMULON_EVAL_STRUCTURAL_EDIT_SHAPE_H_

#include <cstddef>
#include <cstdint>
#include <optional>

#include "sheet_metadata.h"

namespace formulon {

class Workbook;
struct TableMetadata;

namespace parser {
class AstNode;
}  // namespace parser

namespace eval {

/// Whether every static reference in `root` moves by the cell rule when `edit` is applied to `edited_sheet`.
/// `formula_sheet` resolves unqualified references; without one (a defined-name body) an unqualified reference
/// counts as reshaped, because it resolves against each reader's own sheet. Defined names, structured
/// references, 3-D and external references are left to the callers' other checks.
bool references_translate(const parser::AstNode& root, std::optional<std::uint16_t> formula_sheet,
                          std::size_t edited_sheet, const StructuralEdit& edit, const Workbook& workbook);

/// Whether a static reference in `root`, resolved from `formula_sheet`, lies on `sheet`. Without a formula sheet (a
/// defined-name body) an unqualified reference lies on no sheet. Like `references_translate`, it leaves defined
/// names, structured references, 3-D and external references to other paths.
bool references_sheet(const parser::AstNode& root, std::optional<std::uint16_t> formula_sheet, std::size_t sheet,
                      const Workbook& workbook);

/// Whether `edit` on `edited_sheet` changes `table`'s rectangle other than by translating it.
bool table_reshaped(const TableMetadata& table, std::size_t edited_sheet, const StructuralEdit& edit);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_STRUCTURAL_EDIT_SHAPE_H_
