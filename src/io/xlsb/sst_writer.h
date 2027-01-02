//
// MS-XLSB shared-string table emitter.
//
// The cell writer interns text payloads into the `SharedStrings` table the
// OOXML writer also uses, so both formats key entries on the text AND its
// phonetic guide, and replaces `Value::Text` cells with a `BrtCellIsst`
// record pointing at the index. `emit_sst` packages the interned strings
// as a sequence of `BrtBeginSst | BrtSSTItem* | BrtEndSst` records.
//
// The writer emits plain (non-rich) entries only: `flags` carries the
// phonetic bit when the entry has a guide and is otherwise `0x00`, and
// rich-format runs are never produced. Both shapes are what `read_sst`
// recognises.
//
// Design references:
//   * [MS-XLSB] §2.4.293 (BrtSSTItem), §2.4.290 (BrtBeginSst),
//     §2.5.87 (RichStr)

#ifndef FORMULON_IO_XLSB_SST_WRITER_H_
#define FORMULON_IO_XLSB_SST_WRITER_H_

#include <cstdint>
#include <vector>

#include "io/ooxml/shared_strings_writer.h"
#include "io/xlsb/run_fonts.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace io {
namespace xlsb {

/// Serialises `sst` as the body of `xl/sharedStrings.bin`.
///
/// Layout:
///   * `BrtBeginSst` payload — `(u32 cstTotal, u32 cstUnique)`. `cstTotal`
///     counts every cell reference passed through `intern`, while
///     `cstUnique` is the number of distinct entries in `sst`.
///   * One `BrtSSTItem` per entry: `(u8 flags, XLWideString)`, followed
///     by its formatted runs and by the phonetic tail when the entry
///     carries them. A run names its font by its index in `fonts`; Excel
///     stores no entry for a first run without a font.
///   * `BrtEndSst` (empty payload).
///
/// The phonetic tail stores the kana once, concatenated across every
/// run, then `(u32 count)` and one `(u16 ichFirst, u16 ichMom, u16
/// cchMom)` per run: where this run's kana starts inside the
/// concatenation, which surface-text offset it reads, and how many
/// surface characters it covers. A run's kana ends where the next one's
/// starts. The closing `(u16 ifnt, u16 flags)` carries the phonetic font
/// and the annotation type / alignment from `PhoneticProperties`;
/// `PhoneticRun` supplies the reading spans while those properties carry
/// their rendering metadata. The OOXML writer emits the corresponding
/// `<phoneticPr>` beside non-empty run lists.
///
/// The returned bytes are a complete XLSB part body ready to be
/// stored as `xl/sharedStrings.bin`. Fails with `kIoFeatureNotWritable`
/// when a run starts, or its font sits, past the u16 field of a StrRun,
/// and with `kOutOfMemory` when the heap cannot hold the body.
Expected<std::vector<std::uint8_t>, Error> emit_sst(const SharedStrings& sst, const RunFonts& fonts);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_SST_WRITER_H_
