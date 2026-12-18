//
// Reference formula text -> the cell rectangles it denotes. The formula is
// resolved as a reference, never evaluated for values: names resolve through
// their bodies, reference-returning calls (OFFSET, INDEX, INDIRECT) through
// `eval_reference_area`, and a union yields its areas in order.

#ifndef FORMULON_EVAL_REFERENCE_AREAS_H_
#define FORMULON_EVAL_REFERENCE_AREAS_H_

#include <cstddef>
#include <optional>
#include <string_view>
#include <vector>

#include "sheet_rect.h"
#include "utils/expected.h"

namespace formulon {

class Workbook;

namespace eval {

class FunctionRegistry;

/// Resolves `formula` (a leading `=` is ignored) to rectangles. Unqualified
/// references and bare names belong to `host_sheet`; without one an
/// unqualified reference fails and a bare name sees workbook-scoped names
/// only. Names (`[0]!N`, `Sheet!N`, bare) resolve through their bodies, so a
/// union, spill or `OFFSET` body works. Whole columns / rows keep their full
/// extent. Fails with a short reason for unparseable text, an undefined name,
/// `#REF!`, an external, unknown-sheet or non-reference result.
Expected<std::vector<SheetRect>, const char*> resolve_reference_areas(const Workbook& wb,
                                                                      std::optional<std::size_t> host_sheet,
                                                                      std::string_view formula,
                                                                      const FunctionRegistry& registry);

/// `resolve_reference_areas` for a defined-name body, where a top-level comma is the union operator
/// (`Sheet1!$A$1,Sheet1!$B$1`).
Expected<std::vector<SheetRect>, const char*> resolve_name_body_areas(const Workbook& wb,
                                                                      std::optional<std::size_t> host_sheet,
                                                                      std::string_view body,
                                                                      const FunctionRegistry& registry);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_REFERENCE_AREAS_H_
