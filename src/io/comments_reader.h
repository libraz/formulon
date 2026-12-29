//
// Reader for `xl/comments<N>.xml`. Each comments part carries a
// per-workbook author table plus a flat list of `<comment>` elements
// each anchored at a single cell. The reader resolves authors against
// the table inline and produces a list of `CellComment` records ready
// for assignment to the owning sheet.
//
// Rich-text fidelity: a `<comment>` body may contain `<r>` runs with
// per-run formatting. This reader concatenates every run's `<t>` text
// into a single plain-text payload (no per-run formatting is preserved).
// The writer re-emits the same plain text on save; rich-text editing in
// the engine is out of scope for this bundle.

#ifndef FORMULON_IO_COMMENTS_READER_H_
#define FORMULON_IO_COMMENTS_READER_H_

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon::io {

/// Decodes the bytes of an `xl/comments<N>.xml` part into a flat list
/// of `CellComment` records, in document order. Rich-text runs are
/// concatenated into the comment's plain-text payload.
///
/// Errors:
///   * `kIoXmlParse` on malformed XML.
///   * `kIoSheetCorrupt` on a missing root.
///
/// A comment whose `ref=` is missing or not an A1 cell is skipped and logged;
/// `skipped`, when non-null, receives how many were. When `authors` is
/// non-null it receives the `<authors>` table in order.
Expected<std::vector<CellComment>, Error> read_comments(const std::vector<std::uint8_t>& bytes,
                                                        std::vector<std::string>* authors = nullptr,
                                                        std::uint32_t* skipped = nullptr);

/// The prefixes (no colon) a VML drawing's text declares for the VML, Office
/// and Excel namespaces; `v`, `o` and `x` for a namespace it does not declare,
/// as in a shape cut from a drawing.
struct VmlPrefixes {
  std::string v = "v";
  std::string o = "o";
  std::string x = "x";
};
VmlPrefixes vml_prefixes(std::string_view vml);

/// `vml` with its VML, Office and Excel prefixes respelled `v`, `o` and `x`
/// in element and attribute names and declarations, as Excel writes them; a
/// different namespace bound to one of those names takes a free name. Excel
/// reads a drawing by namespace, whatever its prefixes.
std::string canonical_vml_prefixes(std::string_view vml);

/// Offset of the first `<qname` start tag at or after `from` in VML text
/// whose name ends there (`<x:Row>` but not `<x:RowHidden/>`), or npos.
/// `qname` is spelled with the canonical prefixes.
std::size_t find_vml_element(std::string_view text, std::string_view qname, std::size_t from = 0);

/// Copies visibility, box geometry and the shape's element text from the note
/// shapes of a comment VML drawing onto the `comments` anchored at the same cells. The drawing is
/// scanned as text, since Excel's VML is not always well-formed XML.
void apply_vml_note_shapes(std::string_view vml, std::vector<CellComment>& comments);

/// The note shapes a sheet's source comment VML is recorded as read with. A
/// note the reader skipped left its shape in that drawing, so the record then
/// names one shape the model lacks and a save regenerates the drawing.
std::vector<CommentShape> comment_shapes_read_with(const Sheet& sheet, std::uint32_t skipped_notes);

/// The shapes of a comment VML drawing that are not notes (form controls such
/// as checkboxes and buttons), each preceded by the shape types other than the
/// note type `_x0000_t202`, as verbatim text. Excel keeps both kinds in one
/// drawing, so a drawing regenerated from the notes must carry these too.
std::string vml_non_note_shapes(std::string_view vml);

}  // namespace formulon::io

#endif  // FORMULON_IO_COMMENTS_READER_H_
