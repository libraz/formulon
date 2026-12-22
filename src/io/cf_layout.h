//
// The conditional-format blocks a save writes. Excel orders a sheet's blocks
// by their sqref areas when it opens a book and keeps that order after: an
// edit leaves kept blocks in place and appends the blocks it creates. A save
// groups blocks by sqref and orders the rules of a block by priority, blocks
// in model order. The xlsx writer, the xlsb writer and the xlsx dxf collector
// all walk this view, so the written order and the dxf order cannot disagree.

#ifndef FORMULON_IO_CF_LAYOUT_H_
#define FORMULON_IO_CF_LAYOUT_H_

#include <optional>
#include <string>
#include <vector>

#include "cf/cf_types.h"

namespace formulon::io {

/// One block of the saved layout. The pointers borrow from the model blocks
/// passed to `cf_saved_layout` and live as long as they do.
struct CfBlockView {
  const std::vector<cf::CFCellRange>* sqref = nullptr;
  bool pivot_scope = false;
  const std::optional<std::string>* ext_lst_raw = nullptr;
  std::vector<const cf::CFRule*> rules;  ///< By priority, ties in model order.
};

/// The blocks a save writes for `formats`, in model order. Model blocks with
/// an identical sqref sequence and equal `pivot_scope`, none carrying
/// `ext_lst_raw`, combine into one view at the first one's place; a block with
/// `ext_lst_raw` stays its own view.
std::vector<CfBlockView> cf_saved_layout(const std::vector<cf::ConditionalFormat>& formats);

/// Orders `formats` as Excel does when it opens a book: blocks compare their
/// sqref areas in turn as (first column, first row, last column, last row);
/// where one sqref is a prefix of the other the longer goes first, and equal
/// sqrefs go by lowest rule priority, then model order.
void order_cf_blocks_as_opened(std::vector<cf::ConditionalFormat>& formats);

}  // namespace formulon::io

#endif  // FORMULON_IO_CF_LAYOUT_H_
