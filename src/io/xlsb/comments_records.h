//
// The worksheet comments part of an xlsb package (`xl/commentsN.bin`): the
// author list, then per note a revision-uid wrapper, its cell, and its text as
// a `RichStr` whose runs name fonts in the styles part's font table.

#ifndef FORMULON_IO_XLSB_COMMENTS_RECORDS_H_
#define FORMULON_IO_XLSB_COMMENTS_RECORDS_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

#include "io/xlsb/record.h"
#include "io/xlsb/run_fonts.h"
#include "sheet_metadata.h"
#include "styles.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace io {
namespace xlsb {

/// Decodes a comments part. A run's font index resolves through `fonts`; one
/// outside it leaves the run's font unset. `authors_out` receives the author
/// list in stored order. A note whose range lies outside the grid is skipped
/// and logged; `skipped`, when non-null, receives how many were.
Expected<std::vector<CellComment>, Error> read_comments_bin(ByteSpan part, const std::vector<FontRecord>& fonts,
                                                            std::vector<std::string>* authors_out,
                                                            std::uint32_t* skipped = nullptr);

/// Encodes `notes` (a sheet's notes and thread stubs) as a comments part, in
/// row-major cell order. A note without a uid takes the one Excel assigns,
/// built from `sheet_index` and its position. Fails with
/// `kIoFeatureNotWritable` when a run starts, or its font sits, past the u16
/// field of a StrRun.
Expected<std::vector<std::uint8_t>, Error> write_comments_bin(std::vector<CellComment> notes, std::size_t sheet_index,
                                                              const RunFonts& fonts);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_COMMENTS_RECORDS_H_
