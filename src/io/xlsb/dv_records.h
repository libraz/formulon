//
// MS-XLSB data-validation container codec: BrtBeginDVals .. BrtEndDVals to
// and from `Sheet::validations()`. Layouts follow Excel 365 (macOS)
// re-saves against the .xlsx Excel wrote for the same book:
//
//   * BrtBeginDVals (573): fWnClosed u16, xLeft, yTop, unused u32 (all 0
//     in every sample), then idvMac u32 = number of BrtDVal records.
//   * BrtDVal (64): a u32 flag word -- valType bits 0-3, errStyle 4-6,
//     fStrLookup 7 (set exactly for an inline `"a,b"` list), fAllowBlank 8,
//     fSuppressCombo 9 (OOXML showDropDown), mdImeMode 10-17 (noControl 0, on 1,
//     off 2, then the .xlsx schema order to halfHangul 10; the `imeMode`
//     attribute in `DataValidation::extra_attrs`),
//     fShowInputMsg 18, fShowErrorMsg 19, typOperator 20-23 -- then an
//     Sqrfx, errorTitle / error / promptTitle / prompt as nullable wide
//     strings, and two formulas (cce 0 when absent). valType, errStyle and
//     typOperator number their values as `DataValidation` does.
//   * Each BrtDVal may be preceded by an alternate-content wrapper holding
//     its revision uid (BrtACBegin, BrtUid, BrtACEnd); the wrapper is
//     consumed, and an .xlsx `xr:uid` is not written into one. A wrapper
//     no validation record directly follows is dropped.
//   * A validation naming another sheet is stored only in the future-record
//     container BrtFRTBegin, BrtBeginDVals14 (1054: a zero FRTHeader, then
//     BrtBeginDVals's fields), BrtDVal14 (1053) records, BrtEndDVals14
//     (1154), BrtFRTEnd. BrtDVal14 is an FRTHeader (fSqref, plus fFormula
//     when a formula is present), one FRTSqref (flags 0x02, Sqrfx), the
//     FRTFormulas in slot order, then BrtDVal's flag word with bit 24 / 25
//     set for a present formula1 / formula2, and its four strings. There is
//     no separate formula size field.
//
// A list validation's formula is reference class, every other one value
// class, all relative to the sqref's bounding-box top-left.

#ifndef FORMULON_IO_XLSB_DV_RECORDS_H_
#define FORMULON_IO_XLSB_DV_RECORDS_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "io/xlsb/feature_formula.h"
#include "io/zip_reader.h"
#include "sheet.h"
#include "sheet_passthrough.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace io {
namespace xlsb {

inline constexpr std::uint16_t kBrtBeginDVals = 573;
inline constexpr std::uint16_t kBrtEndDVals = 574;

/// The validations one BrtBeginDVals container holds, and the number of its BrtDVal records outside the supported
/// set. A container with any such record is kept as read; `place_listed_validations` rewrites it on save.
struct DvBlock {
  std::vector<DataValidation> validations;
  std::uint32_t undecoded = 0;
};

/// Decodes one framed container. Returns nothing when its framing, header or record count does not hold; the caller
/// then keeps the bytes. Otherwise `container_attrs` receives the header's `<dataValidations>` attributes
/// (disablePrompts, xWindow, yWindow) in escaped XML form.
std::optional<DvBlock> decode_dv_block(ByteSpan block, const FeatureFormulaReadContext& ctx,
                                       std::string* container_attrs);

/// Emits the validations of `validations` that `data_validation_in_x14`
/// leaves in the main records as one framed container; nothing when none
/// covers a cell. `container_attrs` (`Sheet::validations_extra_attrs`)
/// supplies the header's disablePrompts, xWindow and yWindow.
Expected<void, Error> emit_dv_block(std::vector<std::uint8_t>& dst, const std::vector<DataValidation>& validations,
                                    const FeatureFormulaWriteContext& ctx, std::string_view own_sheet,
                                    std::string_view container_attrs);

/// Writes the validations `emit_dv_block` would write into the retained BrtBeginDVals container of `records`, as
/// `place_x14_validations` writes BrtDVal14 ones: its adoptable records are rewritten from them in order and the
/// rest appended; a record `decode_dv_block` could not adopt stays verbatim; a container left empty goes. False,
/// with `records` unchanged, when it holds no such container.
Expected<bool, Error> place_listed_validations(std::vector<std::uint8_t>& records,
                                               const std::vector<XlsbExternSheetEntry>& extern_sheets,
                                               const std::vector<DataValidation>& validations,
                                               const FeatureFormulaWriteContext& ctx, std::string_view own_sheet,
                                               std::string_view container_attrs);

/// The validations of `validations` whose unmodelled attributes BrtDVal cannot carry, which the save reports as
/// deferred `data_validations`: any attribute besides `imeMode`, the cosmetic `xr:uid` and a namespace declaration, or
/// an `imeMode` value outside mdImeMode.
std::size_t unwritten_validation_attributes(const std::vector<DataValidation>& validations);

/// Appends every BrtDVal14 of the retained tail `records` to `validations`,
/// and the first container's header attributes to an empty `container_attrs`;
/// each record it cannot adopt is counted in `skipped`.
/// The records stay in the tail as the slots
/// `place_x14_validations` rewrites: a retained future record is what keeps
/// the source BrtExternSheet table seeding the written one, which the 3-D
/// references of a record it cannot adopt index.
void take_x14_validations(const std::vector<std::uint8_t>& records, const FeatureFormulaReadContext& ctx,
                          std::vector<DataValidation>& validations, std::string* container_attrs,
                          std::uint32_t* skipped);

/// Writes the validations `data_validation_in_x14` selects into `tail`'s
/// BrtDVal14 records: the first retained container's adoptable records are
/// rewritten from them in order and the rest appended to it, or to a new
/// container after the x14 CF one. A record `take_x14_validations` could not
/// adopt stays verbatim; a container left empty goes. The container header
/// carries `container_attrs` only when no BrtBeginDVals container is written:
/// `listed_kept` is false (`place_listed_validations` placed no retained one)
/// and no validation is left for one.
Expected<void, Error> place_x14_validations(XlsbSheetTail& tail, const std::vector<DataValidation>& validations,
                                            const FeatureFormulaWriteContext& ctx, std::string_view own_sheet,
                                            std::string_view container_attrs, bool listed_kept);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_DV_RECORDS_H_
