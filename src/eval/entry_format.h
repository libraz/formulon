// The number format a formula entered into a General cell gives that cell.
//
// Excel reads it from the formula's tree alone, before and apart from its
// value: a date or time call originates one, a same-sheet reference reads
// the format its cell shows, and `+`, `-` and a few aggregators pass on the
// first one among their operands. Everything else gives none.

#ifndef FORMULON_EVAL_ENTRY_FORMAT_H_
#define FORMULON_EVAL_ENTRY_FORMAT_H_

#include <cstdint>

#include "parser/ast.h"

namespace formulon {

class Sheet;
struct StylesTable;

namespace eval {

/// The number format id `root`, entered on `sheet`, gives a cell that shows
/// General; 0 for none.
std::uint16_t entry_number_format(const parser::AstNode& root, const Sheet& sheet, const StylesTable& styles);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_ENTRY_FORMAT_H_
