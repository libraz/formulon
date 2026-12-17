// Record ids shared by the future-record (FRT / AC) wrappers, the x14
// conditional-formatting, data-validation, sparkline and print-option records
// around them, and the autofilter / table-style records several readers
// dispatch on.

#ifndef FORMULON_IO_XLSB_FRT_RECORDS_H_
#define FORMULON_IO_XLSB_FRT_RECORDS_H_

#include <array>
#include <cstdint>

#include "io/xlsb/record.h"
#include "io/zip_reader.h"

namespace formulon {
namespace io {
namespace xlsb {

inline constexpr std::uint16_t kFrtBegin = 35;
inline constexpr std::uint16_t kFrtEnd = 36;
inline constexpr std::uint16_t kBeginCalcFeatures = 5095;
inline constexpr std::uint16_t kEndCalcFeatures = 5096;
inline constexpr std::uint16_t kCalcFeature = 5097;
inline constexpr std::uint32_t kCalcFeaturesFrt = 0x00001100U;
/// The workbook's Compatibility Version stamp, in its own FRT block before
/// BrtEndBook: u32 reserved (0), u32 warnBelowVersion (0 = none), u32 setVersion.
inline constexpr std::uint16_t kWorkbookCompatibilityVersion = 5135;
/// The FRT-begin payload Excel writes around it.
inline constexpr std::uint32_t kWorkbookCompatibilityVersionFrt = 0x0002004DU;
inline constexpr std::uint16_t kAcBegin = 37;
inline constexpr std::uint16_t kAcEnd = 38;
/// BrtAbsPath15: the book's folder (XLWideString), inside an AC block.
inline constexpr std::uint16_t kBrtAbsPath15 = 2071;

inline constexpr std::uint16_t kBeginAFilter = 161;
inline constexpr std::uint16_t kTableStyleClient = 513;

/// The rich-data AutoFilter column (the `.xlsx` `xlrd2:filterColumn` extension): inside BrtBeginFilterColumn, a column
/// block around a filters block, each wrapped in an FRT block with this begin payload. As Excel writes them, the
/// filters begin carries 12 zero bytes and a date-group item is u32 0, the BrtAFilterDateGroupItem body, u32 ~0.
inline constexpr std::uint32_t kRichFilterFrt = 0x00020003U;
inline constexpr std::uint16_t kRichFiltersBegin = 5081;
inline constexpr std::uint16_t kRichFiltersEnd = 5082;
inline constexpr std::uint16_t kRichFilterValue = 5083;
inline constexpr std::uint16_t kRichFilterColumnBegin = 5084;
inline constexpr std::uint16_t kRichFilterColumnEnd = 5085;
inline constexpr std::uint16_t kRichFilterDateGroup = 5094;

/// BrtTableStyleClient flag bits.
inline constexpr std::uint16_t kStyleClientFirstColumn = 0x01U;
inline constexpr std::uint16_t kStyleClientLastColumn = 0x02U;
inline constexpr std::uint16_t kStyleClientRowStripes = 0x04U;
inline constexpr std::uint16_t kStyleClientColumnStripes = 0x08U;
inline constexpr std::uint16_t kStyleClientRowHeaders = 0x10U;
inline constexpr std::uint16_t kStyleClientColumnHeaders = 0x20U;

inline constexpr std::uint16_t kBeginSparklineGroup = 1041;
inline constexpr std::uint16_t kEndSparklineGroup = 1042;
inline constexpr std::uint16_t kSparkline = 1043;
inline constexpr std::uint16_t kBeginCondFmt14 = 1046;
inline constexpr std::uint16_t kEndCondFmt14 = 1047;
inline constexpr std::uint16_t kBeginCfRule14 = 1048;
inline constexpr std::uint16_t kCfvo14 = 1050;
inline constexpr std::uint16_t kDVal14 = 1053;
inline constexpr std::uint16_t kBeginDVals14 = 1054;
inline constexpr std::uint16_t kBeginSparklines = 1056;
inline constexpr std::uint16_t kEndSparklines = 1057;
inline constexpr std::uint16_t kBeginSparklineGroups = 1058;
inline constexpr std::uint16_t kEndSparklineGroups = 1059;
inline constexpr std::uint16_t kBeginCfs14 = 1135;
inline constexpr std::uint16_t kEndCfs14 = 1136;
inline constexpr std::uint16_t kEndDVals14 = 1154;
inline constexpr std::uint16_t kUid = 3072;

/// BrtACBegin payload of a revision-uid wrapper (BrtACBegin, BrtUid, BrtACEnd).
inline constexpr std::array<std::uint8_t, 6> kAcUidBeginPayload = {0x01, 0x00, 0x00, 0x10, 0x00, 0x80};

/// True when `payload` is the BrtACBegin payload of a revision-uid wrapper.
bool is_acuid_begin(ByteSpan payload);

/// True when the three records are a revision-uid wrapper: BrtACBegin, a 16-byte BrtUid, an empty BrtACEnd.
bool is_acuid_wrapper(const XlsbRecord& begin, const XlsbRecord& uid, const XlsbRecord& end);

/// BrtACBegin payload of a sparkline group's revision-uid wrapper.
inline constexpr std::array<std::uint8_t, 6> kGroupUidBeginPayload = {0x01, 0x00, 0x02, 0x10, 0x00, 0x80};
/// BrtACBegin payload of a note's revision-uid wrapper.
inline constexpr std::array<std::uint8_t, 6> kNoteUidBeginPayload = {0x01, 0x00, 0x02, 0x11, 0x00, 0x80};
/// BrtACBegin payload of a custom table style's revision-uid wrapper.
inline constexpr std::array<std::uint8_t, 6> kTableStyleUidBeginPayload = {0x01, 0x00, 0x01, 0x11, 0x00, 0x80};

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_FRT_RECORDS_H_
