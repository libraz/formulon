//
// Decoding of the global records of `xl/workbook.bin`: the sheet bundle,
// date system and protection, the `BrtName` table, the supporting-book list
// and the `BrtExternSheet` table that `PtgRef3d` / `PtgNameX` resolve
// through. Consumed by the package reader (`reader.cpp`).

#ifndef FORMULON_IO_XLSB_WORKBOOK_BIN_READER_H_
#define FORMULON_IO_XLSB_WORKBOOK_BIN_READER_H_

#include <cstdint>
#include <memory>
#include <string>
#include <vector>

#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/workbook_props_records.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {

/// One decoded entry of the workbook's sheet bundle.
///
///   * `name`  — display name of the sheet.
///   * `rid`   — workbook-rels relationship id pointing at the sheet
///               binary part.
struct SheetBundleEntry {
  std::string name;
  std::string rid;
  /// The sheet's `iTabID`, which `Sheet::source_sheet_id` carries.
  std::uint32_t tab_id = 0;
  /// The sheet's `hsState`, which shares its numbering with
  /// `SheetVisibility` and so is carried across whole. Very-hidden stays
  /// distinct from hidden: it is the state that keeps a sheet out of
  /// Excel's "Unhide" dialog.
  SheetVisibility visibility = SheetVisibility::kVisible;
};

/// Workbook-global fields needed while constructing the model.
struct WorkbookBinInfo {
  std::vector<SheetBundleEntry> sheets;
  bool date1904 = false;
  /// `<workbookProtection>` rebuilt from BrtBookProtection(Iso); empty
  /// when the book is unprotected or the records were not decodable.
  std::string protection_xml;
  /// `<fileSharing>` rebuilt from BrtFileSharing(Iso); empty when absent or
  /// not decodable.
  std::string file_sharing_xml;
  /// `<workbookPr>` rebuilt from BrtWbProp; empty when every field holds
  /// its default.
  std::string workbook_pr_xml;
  /// `<bookViews>` rebuilt from the BrtBookView records; empty when none.
  std::string book_views_xml;
  /// BrtAbsPath15: the folder the book was saved in, as stored; empty when absent.
  std::string abs_path;
  /// `<fileVersion>` rebuilt from BrtFileVersion; empty when absent or not decodable.
  std::string file_version_xml;
  /// Ordered calc-feature names decoded from the workbook FRT block.
  std::vector<std::string> calc_features;
  /// Workbook records that were present but could not be represented.
  std::uint32_t skipped_feature_count = 0;
  /// BrtCalcProp, when the stream carries one.
  bool has_calc_props = false;
  XlsbCalcProps calc_props;
};

/// Installs the workbook globals of `info` (date system, file version,
/// calc features, `<workbookPr>`, protection, windows and calc settings) on `wb`.
void ApplyWorkbookBinInfo(const WorkbookBinInfo& info, Workbook& wb);

/// Decodes the supporting-book list from `xl/workbook.bin` into one
/// entry per book, in `BrtExternSheet`'s `iSupBook` order. The value is
/// `0` for this workbook and `N >= 1` for the N-th package external book
/// in order, which is the number the equivalent xlsx formula text spells
/// as `[N]`. A recognized add-in is also `0`, distinguished by its
/// non-null `addin_names`; other add-ins occupy an unresolved external-book slot.
///
/// Layout verified against Excel-365-produced `xl/workbook.bin` files:
/// the books are the records between `BrtBeginExternals` and
/// `BrtEndExternals`, one record each, and the record id alone says
/// which kind it is. Only `BrtSupSelf` is this workbook; `BrtSupSame`
/// remains counted as an external book. An empty `BrtSupAddin` followed
/// immediately by valid `BrtSupAddinName` records carries a separate list
/// of add-in names and consumes no package external-link index. A name that
/// is not one function-name token makes the whole add-in book unresolved.
///
/// A workbook can legitimately have no self entry: one whose only
/// qualified references are cross-workbook carries a single
/// `BrtSupBookSrc`, so `iSupBook == 0` is then an external book. That
/// case is why this list has to be read rather than assumed.
///
/// A `BrtSupBookSrc` also names the relationship its external link part
/// hangs off, which is how a `[N]` is turned back into a package part.
/// That id is retained on the entry; the other kinds leave it empty.
struct XlsbSupBook {
  std::uint32_t external_book = 0;
  std::string rel_id;
  /// Names from the `BrtSupAddinName` list after `BrtSupAddin`; null for
  /// every other supporting-book kind. Add-in books are not package links.
  std::shared_ptr<std::vector<std::string>> addin_names = nullptr;
};

/// Decodes `xl/workbook.bin` to extract the ordered sheet-bundle list and
/// the workbook globals. Other records are skipped.
Expected<WorkbookBinInfo, Error> DecodeWorkbookBin(const std::vector<std::uint8_t>& body);

/// Decodes the workbook-scope `BrtName` table (declaration order).
Expected<std::vector<XlsbName>, Error> DecodeWorkbookNames(const std::vector<std::uint8_t>& body);

/// Decodes the supporting-book list in `BrtExternSheet`'s `iSupBook` order.
Expected<std::vector<XlsbSupBook>, Error> DecodeSupBooks(const std::vector<std::uint8_t>& body);

/// Decodes the `BrtExternSheet` table into `(itabFirst, itabLast)` ranges.
Expected<std::vector<XlsbSheetRange>, Error> DecodeExternSheet(const std::vector<std::uint8_t>& body,
                                                               const std::vector<XlsbSupBook>& books);

/// Registers every user-visible `BrtName` entry as a workbook defined name.
/// A name flagged `fFunc` without `fProc` names no macro and loses the flag,
/// counted in `*skipped_feature_count`.
Expected<void, Error> RegisterDefinedNames(const std::vector<std::uint8_t>& body,
                                           const std::vector<XlsbName>& name_table,
                                           const std::vector<std::string>& sheet_names,
                                           const std::vector<XlsbSheetRange>& sheet_ranges,
                                           const XlsbExternalBooks& external_books, Workbook& wb,
                                           std::uint32_t* undecoded_defined_name_count,
                                           std::uint32_t* skipped_feature_count);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_WORKBOOK_BIN_READER_H_
