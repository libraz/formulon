//
// MS-XLSB per-cell record emitter. The sheet writer walks each
// populated row and calls `emit_cell` for every column slot, which
// dispatches on the cell's `Value::kind()` (and on the presence of a
// formula text) to produce the appropriate `BrtCell*` /
// `BrtFmla*` record bytes.
//
// The dispatcher covers literal cells (number, boolean, text, error,
// blank) and formula cells. A formula cell's `formula_text` is parsed to
// the engine AST and lowered to a Ptg (`rgce`) byte stream via
// `io::xlsb::encode_ptgs`, spliced into a `BrtFmla*` record matching the
// cached value's kind. A formula that cannot be parsed or lowered (a
// token outside the supported Ptg set, e.g. a reference to an OLE / DDE
// link) is written as its cached literal value instead. The caller
// receives a downgrade count so this intentionally lossy path is visible.
//
// Design references:
//   * [MS-XLSB] §2.4.x (per-cell record types)

#ifndef FORMULON_IO_XLSB_CELL_WRITER_H_
#define FORMULON_IO_XLSB_CELL_WRITER_H_

#include <cstdint>
#include <string>
#include <vector>

#include "cell.h"
#include "data_table.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/sst_writer.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"

namespace formulon {
namespace io {
namespace xlsb {

/// Appends the byte-level XLSB record(s) for `cell` at column `col`
/// into `dst`. The caller is responsible for emitting the enclosing
/// `BrtRowHdr` for `row` exactly once before the run of cells that
/// share that row.
///
/// Behaviour:
///   * `Number`  → `BrtCellRk` when the value round-trips through RK
///     encoding (`rk_round_trips_value(...)`); otherwise `BrtCellReal`
///     with the full IEEE 754 double payload.
///   * `Bool`    → `BrtCellBool` (1-byte payload).
///   * `Text`    → `BrtCellIsst` referencing the SST index returned by
///     `sst.intern(...)`. Inline strings are not emitted; the SST
///     interns deduplicate text cells.
///   * `Error`   → `BrtCellError` with the OOXML wire code (or `0x09`
///     for `ErrorCode::Unknown`).
///   * `Blank`   → `BrtCellBlank` (cell-header only).
///   * Formula cells (`cell.formula_text` non-empty) → `BrtFmla*` with
///     the parsed-and-encoded Ptg stream. `sheet_names` resolves a
///     qualified reference's sheet to its 0-based `ixti`.
///
/// On an unsupported formula, writes `cached_value` as a literal and
/// increments `downgraded_formula_count` (when non-null) instead of
/// aborting the whole package.
///
/// `scratch` is a caller-owned buffer the record payloads are built in; it is
/// cleared per record and shared by the `emit_*` functions below.
///
/// `row` is used only for diagnostic logs; it does not appear in the
/// cell payload (the enclosing `BrtRowHdr` carries the row index).
/// `xf_index` is the saved cell xf, which replaces `cell.xf_index` in the
/// record; the same holds for the anchors below.
/// `always_calculates` sets a formula record's fAlwaysCalc
/// (`io::formula_cell_always_calculates`).
Expected<void, Error> emit_cell(std::vector<std::uint8_t>& dst, std::vector<std::uint8_t>& scratch, const Cell& cell,
                                std::uint32_t row, std::uint32_t col, std::uint32_t xf_index, bool always_calculates,
                                SharedStrings& sst, const std::vector<std::string>& sheet_names,
                                const SheetRangeTable& sheet_ranges, const NameTable& name_table, ExcelHost host,
                                std::uint32_t* downgraded_formula_count = nullptr,
                                const NameShapes& name_shapes = NameShapes(), std::int32_t host_itab = -1);

/// Emits a `BrtCellBlank` for column `col` with style `xf_index`: a blank
/// coordinate that carries only its own format (a style-run column). The
/// caller has emitted the row's `BrtRowHdr`.
void emit_blank(std::vector<std::uint8_t>& dst, std::vector<std::uint8_t>& scratch, std::uint32_t col,
                std::uint32_t xf_index);

/// Encodes the formula of `master`, the master of a shared formula at
/// `(row, col)`, as the group's `BrtShrFmla` holds it: relative references as
/// offsets from the master (`PtgRefN`).
Expected<EncodedFormula, Error> encode_shared_formula(const Cell& master, std::uint32_t row, std::uint32_t col,
                                                      const std::vector<std::string>& sheet_names,
                                                      const SheetRangeTable& sheet_ranges, const NameTable& name_table,
                                                      ExcelHost host, const NameShapes& name_shapes,
                                                      std::int32_t host_itab);

/// Emits a cell of a shared formula as Excel writes one: a `BrtFmla*` record
/// typed by the cell's cached value whose tokens are a lone `PtgExp` naming
/// the master `(master_row, master_col)`. On the master (`tokens` non-null) a
/// `BrtShrFmla` over the group's `ref` carrying `tokens` follows the record.
/// `always_calculates` sets the cell record's fAlwaysCalc.
void emit_shared_formula_cell(std::vector<std::uint8_t>& dst, std::vector<std::uint8_t>& scratch, const Cell& cell,
                              std::uint32_t col, std::uint32_t xf_index, bool always_calculates,
                              std::uint32_t master_row, std::uint32_t master_col, const MergeRange& ref,
                              const EncodedFormula* tokens);

/// Emits the anchor cell of a spilled dynamic-array formula, matching how
/// Excel structures one: a `BrtFmla*` "shell" record (typed by
/// `anchor_value`) whose `CellParsedFormula` is a lone `PtgExp` token
/// pointing back at the anchor, immediately followed by a `BrtArrFmla`
/// record carrying the real Ptg tokens and the spill footprint
/// (`anchor_row`/`col` .. `last_row`/`last_col`). Every phantom cell in
/// the footprint carries the same shell (see `emit_array_phantom`); the
/// real tokens appear exactly once, here. `always_calculates` sets
/// fAlwaysCalc on both records; `recalc_marked` (`Workbook::saved_recalc_marks`)
/// sets it on the cell record alone, as `.xlsx` adds `ca` without `aca`. Returns the encode error when
/// `cell.formula_text` cannot be lowered to the supported Ptg set.
Expected<void, Error> emit_array_anchor(
    std::vector<std::uint8_t>& dst, std::vector<std::uint8_t>& scratch, const Cell& cell, const Value& anchor_value,
    bool always_calculates, bool recalc_marked, std::uint32_t col, std::uint32_t xf_index, std::uint32_t anchor_row,
    std::uint32_t last_row, std::uint32_t last_col, const std::vector<std::string>& sheet_names,
    const SheetRangeTable& sheet_ranges, const NameTable& name_table, ExcelHost host, SharedStrings& sst,
    std::uint32_t* downgraded_formula_count = nullptr, bool* downgraded_to_literal = nullptr,
    const NameShapes& name_shapes = NameShapes(), std::int32_t host_itab = -1);

/// Emits the anchor cell of a What-If data table: the `BrtTable` record
/// (result range, input cells, flags) followed by the anchor's plain value
/// record, as [MS-XLSB] TABLECELL orders them. The result cells carry no
/// formula in XLSB.
void emit_data_table_anchor(std::vector<std::uint8_t>& dst, std::vector<std::uint8_t>& scratch, const Cell& cell,
                            std::uint32_t col, std::uint32_t xf_index, const DataTable& table, SharedStrings& sst);

/// Emits a phantom cell of a spilled dynamic-array formula: a `BrtFmla*`
/// "shell" record (typed by `cached`, the spilled value at this position)
/// whose `CellParsedFormula` is a lone `PtgExp` token pointing at the
/// region's anchor (`anchor_row`, `anchor_col`). The phantom has no
/// formula of its own; the real tokens live in the anchor's `BrtArrFmla`.
/// `calculate_on_open` sets fAlwaysCalc when the anchor is recalculated every time or marked for recalculation on open.
void emit_array_phantom(std::vector<std::uint8_t>& dst, std::vector<std::uint8_t>& scratch, std::uint32_t col,
                        std::uint32_t xf_index, const Value& cached, std::uint32_t anchor_row, std::uint32_t anchor_col,
                        bool calculate_on_open);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_CELL_WRITER_H_
