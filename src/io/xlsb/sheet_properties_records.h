// BrtWsProp codec: the sheet's `<sheetPr>` code name, tab colour, outline and
// fit-to-page flags to and from the worksheet-properties record; with it the other sheet-level records
// the model owns: BrtWsFmtInfo, BrtPhoneticInfo and the sheet's revision uid.

#ifndef FORMULON_IO_XLSB_SHEET_PROPERTIES_RECORDS_H_
#define FORMULON_IO_XLSB_SHEET_PROPERTIES_RECORDS_H_

#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>
#include <vector>

#include "io/xlsb/record.h"
#include "phonetic.h"
#include "styles.h"
#include "theme.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

class Sheet;
struct SheetFormatDefaults;

namespace io {
namespace xlsb {

/// Decodes `BrtWsProp` into the sheet's raw `<sheetPr>` fragment. Returns
/// `false` when the record carried flag or sync fields the model has no
/// room for.
Expected<bool, Error> decode_ws_prop(const XlsbRecord& rec, Sheet& sheet, std::size_t sheet_index);

/// Decodes `BrtWsFmtInfo` into the sheet's default column/row metrics, a
/// default row height past what Excel opens clamped as Excel does. False,
/// leaving the defaults untouched, for a truncated record, a reserved flag
/// bit, or a width, base width or outline level Excel does not open.
bool decode_ws_fmt_info(const XlsbRecord& rec, Sheet& sheet);

/// Emits `BrtWsFmtInfo` for `defaults`, sizes truncated to the record's
/// units. A size Excel does not hold is written as the record's stand-in
/// (base width 8, no default width, the standard row height) and an outline
/// level past 7 as 7. Always succeeds; `sheet_index` is not used.
Expected<void, Error> emit_ws_fmt_info(std::vector<std::uint8_t>& dst, const SheetFormatDefaults& defaults,
                                       std::size_t sheet_index);

/// The default row height of `defaults` in the twips `emit_ws_fmt_info` writes:
/// the standard row height when it is unset or one Excel does not hold.
std::uint16_t default_row_height_twips(const SheetFormatDefaults& defaults);

/// The base width, default width and default row height of `defaults` Excel
/// does not hold, each of which `emit_ws_fmt_info` writes as its stand-in.
std::size_t unwritable_format_default_count(const SheetFormatDefaults& defaults);

/// True when BrtWsProp writes every member of the `<sheetPr>` fragment `raw`:
/// the code name, the tab colour, `<outlinePr>` applyStyles and
/// showOutlineSymbols (summaryBelow / summaryRight only at their default) and
/// `<pageSetUpPr>` fitToPage. An empty fragment is fully written.
bool sheet_pr_writes_all(std::string_view raw);

/// The `BrtColor` of a tab colour as Excel stores it: the selector, with the
/// literal colour or the theme colour rendered with its tint against `theme`
/// beside it. No colour is the untinted automatic selector.
std::array<std::uint8_t, 8> encode_tab_color(const ColorSpec& spec, const Theme& theme);

/// Emits the worksheet-properties record which starts the mandatory
/// worksheet prefix; a theme tab colour is rendered against `theme`.
void emit_ws_prop(std::vector<std::uint8_t>& dst, const Sheet& sheet, const Theme& theme);

/// Reads `BrtPhoneticInfo` (u16 ifnt, u32 phType, u32 alcH); false for any
/// other shape or an ordinal past 3.
bool decode_phonetic_info(ByteSpan payload, PhoneticProperties& out);

/// Emits `BrtPhoneticInfo` for the sheet's `<phoneticPr>`, else for
/// `absent` (`FontSavePlan::absent_sheet_phonetic`); nothing when both are empty.
void emit_phonetic_info(std::vector<std::uint8_t>& dst, const Sheet& sheet,
                        const std::optional<PhoneticProperties>& absent);

/// Stores the 16-byte GUID of a sheet's revision-uid wrapper as the
/// worksheet root's `xr:uid`.
void set_sheet_uid(Sheet& sheet, const std::uint8_t* guid);

/// Emits the sheet's revision-uid wrapper (BrtACBegin, BrtUid, BrtACEnd),
/// which ends the worksheet. The GUID is the root's `xr:uid`; a sheet
/// without one gets `{00000000-0001-0000-XX00-000000000000}`, `XX` its
/// zero-based position, which is what Excel assigns a sheet it loads
/// without a uid.
void emit_sheet_uid(std::vector<std::uint8_t>& dst, const Sheet& sheet, std::size_t sheet_index);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_SHEET_PROPERTIES_RECORDS_H_
