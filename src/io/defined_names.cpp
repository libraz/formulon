//
// Implementation of the defined-names reader. See defined_name.h for the
// public contract.

#include <algorithm>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/defined_names_internal.h"
#include "io/future_functions.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "parser/ast_format.h"
#include "parser/formula_prefix.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/strings.h"
#include "utils/structured_log.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {
namespace {

/// Parses `localSheetId` if present. OOXML guarantees this is a non-
/// negative integer when emitted; we still defend against malformed
/// input by returning `-1` (workbook scope) on any parse failure rather
/// than rejecting the entire workbook for what is purely passive
/// metadata at this layer.
std::int32_t ParseLocalSheetId(const pugi::xml_attribute& attr) {
  const auto parsed = parse_xml_u32_attr_strict(attr);
  if (!parsed || *parsed > static_cast<std::uint32_t>(INT32_MAX)) {
    return -1;
  }
  return static_cast<std::int32_t>(*parsed);
}

}  // namespace

Expected<std::vector<DefinedName>, Error> read_defined_names(const pugi::xml_document& workbook_doc,
                                                             bool book_has_macro_sheet, ReadDiagnostics* diagnostics) {
  std::vector<DefinedName> out;

  pugi::xml_node wb = workbook_doc.child("workbook");
  if (!wb) {
    // Caller should have validated the root before calling us, but a
    // missing root here is "no defined names", not an error: this layer
    // is called purely for metadata extraction and treats absence as
    // empty.
    return out;
  }
  pugi::xml_node names = wb.child("definedNames");
  if (!names) {
    return out;
  }

  for (pugi::xml_node dn = names.child("definedName"); dn; dn = dn.next_sibling("definedName")) {
    pugi::xml_attribute name_attr = dn.attribute("name");
    if (!name_attr || name_attr.value() == nullptr || *name_attr.value() == '\0') {
      // A name without a name cannot be referenced or held, so it is dropped and the load continues.
      StructuredLog("io.defined_name.unnamed_dropped").warn();
      if (diagnostics != nullptr) {
        ++diagnostics->skipped_feature_count;
      }
      continue;
    }

    DefinedName entry;
    entry.name = attr_text(dn, "name");
    entry.local_sheet_id = ParseLocalSheetId(dn.attribute("localSheetId"));
    entry.hidden = read_xsd_bool(dn, "hidden", false);
    entry.comment = attr_text(dn, "comment");
    {
      std::vector<std::pair<std::string, std::string>> extra;
      capture_unknown_attrs(dn, {"name", "localSheetId", "hidden", "comment"}, extra);
      // Without a macro sheet Excel refuses a name flagged xlm and drops a lone function or vbProcedure flag.
      const auto is_macro_flag = [&dn](const std::pair<std::string, std::string>& attr) {
        return (attr.first == "xlm" || attr.first == "function" || attr.first == "vbProcedure") &&
               read_xsd_bool(dn, attr.first.c_str(), false);
      };
      if (!book_has_macro_sheet && std::any_of(extra.begin(), extra.end(), is_macro_flag)) {
        StructuredLog("io.defined_name.macro_flag_dropped").field("name", std::string_view(entry.name)).warn();
        if (diagnostics != nullptr) {
          ++diagnostics->skipped_feature_count;
        }
        extra.erase(std::remove_if(extra.begin(), extra.end(), is_macro_flag), extra.end());
      }
      append_raw_attrs(entry.extra_attrs, extra);
    }

    // Element text payload — pugixml exposes child text nodes via
    // `.child_value()` for the first text child, which is what writers
    // emit for `<definedName>...</definedName>`. `child_value()` has
    // already undergone XML entity decoding; `AppendOoxmlTextUnescaped`
    // additionally decodes the OOXML `_xHHHH_` control-character escapes
    // the writer emits for this slot, matching every other element-text
    // reader. Strip framing whitespace after that, then one leading '=';
    // interior whitespace stays put so round-tripping a formula that
    // genuinely contains spaces is faithful.
    entry.formula.clear();
    AppendOoxmlTextUnescaped(entry.formula, dn.child_value());
    entry.formula = std::string(strip_formula_prefix(strings::trim(entry.formula)));
    // Canonicalise the storage prefixes Excel tags post-2007 / LET-LAMBDA
    // constructs with (`_xlfn.`, `_xlfn._xlws.`, `_xlws.`, `_xlpm.`) so a
    // defined name holding `_xlfn.LAMBDA(_xlpm.x, ...)` is stored and
    // surfaced in `formula_text` the way Excel's formula bar shows it, and
    // so downstream consumers that re-parse `entry.formula` do not need to
    // special-case the prefixed spelling. A stored `SINGLE(x)` /
    // `ANCHORARRAY(x)` reads back as the `@x` / `x#` the formula bar shows.
    // A future function spelled bare reads as a user-defined one.
    entry.formula = parser::spell_storage_operators(parser::strip_storage_prefixes(
        parser::spell_udf_callees_as_builtin(parser::spell_bare_calls_as_udf(entry.formula, &bare_call_reads_as_udf),
                                             &stored_call_is_builtin),
        &stored_prefix_strips_on_read, &stored_call_is_builtin));

    out.push_back(std::move(entry));
  }

  return out;
}

}  // namespace io
}  // namespace formulon
