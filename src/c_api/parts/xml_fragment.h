//
// Structural validation for the raw-XML-fragment setters on the C ABI.
//
// Several worksheet features are modelled as verbatim XML the engine
// carries through a save cycle unchanged (`<autoFilter>`, and the whole
// print-settings group). Their setters accept caller-authored bytes, so
// the engine confirms only that what arrived is one complete, well-formed
// element with the expected name — schema validation belongs to Excel and
// other OOXML consumers, and rejecting content the engine merely does not
// model would defeat the point of a passthrough. Namespace prefixes are
// respelled as a part read from a file is, so the stored text matches the
// readers' and the XLSB writer's exact names whatever spelling arrived.
//
// The check runs at set time rather than at save time on purpose: a
// fragment that cannot be emitted must not be storable, or the caller
// learns about it from a workbook Excel refuses to open.

#ifndef FORMULON_C_API_PARTS_XML_FRAGMENT_H_
#define FORMULON_C_API_PARTS_XML_FRAGMENT_H_

#include <cstddef>
#include <string>
#include <string_view>

namespace formulon {
namespace c_api {
namespace parts {

/// Outcome of one fragment check. `context` is the machine-friendly
/// `key=value` diagnostic the entry point forwards verbatim into the
/// thread-local error context.
struct FragmentValidation {
  bool valid = false;
  std::string context;
  /// The text to store: `fragment` itself unless a prefix was respelled;
  /// empty when `!valid`.
  std::string canonical;
};

/// Validates that `fragment` parses as exactly one top-level element named
/// `expected_name` in the SpreadsheetML namespace, after its prefixes are
/// respelled by `io::canonicalize_namespace_prefixes` with SpreadsheetML
/// as the default namespace.
///
/// Rejects: a parse failure, a top-level node that is not an element
/// (declaration, comment, processing instruction, doctype), more than one
/// top-level element, and a root whose respelled name differs from
/// `expected_name`: a root in another namespace, or under a prefix the
/// fragment does not declare (`<x:pageSetup/>`).
///
/// An empty `fragment` is the caller's "remove this element" signal and is
/// never passed here — entry points short-circuit before calling.
FragmentValidation validate_single_element_fragment(std::string_view fragment, std::string_view expected_name);

/// Returns `true` when `fragment` is within `limit_bytes`.
///
/// Separate from the structural check so the entry point can map an
/// oversized fragment to `kPreconditionFailed` (a resource bound) rather
/// than `kInvalidArgument` (malformed input), and so the size gate runs
/// before the parser ever sees hostile input.
bool fragment_within_size_limit(std::string_view fragment, std::size_t limit_bytes);

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

#endif  // FORMULON_C_API_PARTS_XML_FRAGMENT_H_
