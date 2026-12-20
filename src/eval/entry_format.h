// The number format a formula entered into a General cell gives that cell.
//
// Excel reads it from the formula's tree alone, before and apart from its
// value: a date or time call originates one, a reference reads the format
// its cell shows (from another sheet only a built-in format), and `+`, `-`
// and a few
// aggregators pass on the first one among their operands, except that a date
// minus a date gives General, which later operands do not replace.
// Everything else gives none.

#ifndef FORMULON_EVAL_ENTRY_FORMAT_H_
#define FORMULON_EVAL_ENTRY_FORMAT_H_

#include <cstddef>
#include <cstdint>

#include "parser/ast.h"

namespace formulon {

class Workbook;

namespace eval {

/// The number format id `root`, entered on sheet `sheet_index` of `book`,
/// gives a cell that shows General; 0 for none.
std::uint16_t entry_number_format(const parser::AstNode& root, const Workbook& book, std::size_t sheet_index);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_ENTRY_FORMAT_H_
