//
// Conditional-format rule patches shared by the update entry points in
// cf_mutate.cpp: the check of a patch against the rule it updates and the merge
// of its SET / CLEAR fields over the rule's current record.

#ifndef FORMULON_C_API_PARTS_CF_RULE_PATCH_H_
#define FORMULON_C_API_PARTS_CF_RULE_PATCH_H_

#include "c_api/formulon_c.h"
#include "cf/cf_types.h"

namespace formulon {
namespace c_api {
namespace parts {

/// Refuses a patch field the rule's type does not use, a malformed op, a SET
/// value that is missing, and counts or percentages out of range.
fm_status_t check_update_patch(const fm_cf_rule_patch_t& patch, const formulon::cf::CFRule& current);

/// Writes every SET and CLEAR field of `patch` over `merged`, the rule as it reads today.
void merge_update_patch(const fm_cf_rule_patch_t& patch, formulon::cf::RuleType type, fm_cf_rule_t* merged);

/// Types whose first formula Excel derives from the rule's other settings.
bool has_derived_formula(formulon::cf::RuleType type);

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

#endif  // FORMULON_C_API_PARTS_CF_RULE_PATCH_H_
