//
// Bits of the flags word that opens an MS-XLSB `BrtName` record. The reader
// and the writer both take their masks from here.

#ifndef FORMULON_IO_XLSB_NAME_RECORD_FLAGS_H_
#define FORMULON_IO_XLSB_NAME_RECORD_FLAGS_H_

#include <cstdint>

namespace formulon {
namespace io {
namespace xlsb {

inline constexpr std::uint32_t kBrtNameFlagHidden = 0x00000001U;
inline constexpr std::uint32_t kBrtNameFlagFunc = 0x00000002U;
inline constexpr std::uint32_t kBrtNameFlagProc = 0x00000008U;
inline constexpr std::uint32_t kBrtNameFlagCalcExp = 0x00000010U;
inline constexpr std::uint32_t kBrtNameFlagBuiltin = 0x00000020U;
inline constexpr std::uint32_t kBrtNameFlagPublished = 0x00008000U;
inline constexpr std::uint32_t kBrtNameFlagWorkbookParam = 0x00010000U;
inline constexpr std::uint32_t kBrtNameFlagFutureFunction = 0x00020000U;
/// fGrp, the function group, sits in bits 6..14.
inline constexpr std::uint32_t kBrtNameGroupShift = 6U;
inline constexpr std::uint32_t kBrtNameGroupMask = 0x1FFU;

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_NAME_RECORD_FLAGS_H_
