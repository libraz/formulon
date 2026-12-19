//
// The functions that pair a reference of several cells with an array literal across their single-value parameters,
// keyed by canonical name and read by eager and lazy dispatch alike. When one such parameter holds a written reference
// of two or more cells and another holds an array literal of two or more elements, the result takes the array's shape;
// its first element is #VALUE!, its second is computed with the reference's first cell and every later one with
// its last cell (row-major). Any other function, and any other mix of arguments, keeps the plain #VALUE! a
// reference of several cells gives in a single-value slot.
//

#ifndef FORMULON_EVAL_PAIRED_REFERENCE_H_
#define FORMULON_EVAL_PAIRED_REFERENCE_H_

#include <cstddef>
#include <string_view>

#include "eval/param_set.h"

namespace formulon {
namespace eval {

/// One function of the pairing rule and the parameters it pairs across.
struct PairedReferenceFunction {
  std::string_view name;  // canonical UPPERCASE
  ParamSet params;
};

/// Every function the pairing rule covers, in ascending canonical-name order.
inline constexpr PairedReferenceFunction kPairedReferenceFunctions[] = {
    {"ACCRINTM", ParamSet::kAll},
    {"AMORDEGRC", ParamSet::kAll},
    {"AMORLINC", ParamSet::kAll},
    {"BESSELI", ParamSet::kAll},
    {"BESSELJ", ParamSet::kAll},
    {"BESSELK", ParamSet::kAll},
    {"BESSELY", ParamSet::kAll},
    {"COUPDAYBS", ParamSet::kAll},
    {"COUPDAYS", ParamSet::kAll},
    {"COUPDAYSNC", ParamSet::kAll},
    {"COUPNCD", ParamSet::kAll},
    {"COUPPCD", ParamSet::kAll},
    {"CUMIPMT", ParamSet::kAll},
    {"CUMPRINC", ParamSet::kAll},
    {"DELTA", ParamSet::kAll},
    {"DISC", ParamSet::kAll},
    {"DOLLARDE", ParamSet::kAll},
    {"DOLLARFR", ParamSet::kAll},
    {"DURATION", ParamSet::kAll},
    {"EDATE", ParamSet::kAll},
    {"EFFECT", ParamSet::kAll},
    {"EOMONTH", ParamSet::kAll},
    {"GESTEP", ParamSet::kAll},
    {"INTRATE", ParamSet::kAll},
    {"MDURATION", ParamSet::kAll},
    // The holiday list and the weekend argument are not paired.
    {"NETWORKDAYS", ParamSet::kFirstAndSecond},
    {"NETWORKDAYS.INTL", ParamSet::kFirstAndSecond},
    {"NOMINAL", ParamSet::kAll},
    {"PRICE", ParamSet::kAll},
    {"PRICEDISC", ParamSet::kAll},
    {"PRICEMAT", ParamSet::kAll},
    {"QUOTIENT", ParamSet::kAll},
    {"RECEIVED", ParamSet::kAll},
    {"WEEKNUM", ParamSet::kAll},
    {"WORKDAY", ParamSet::kFirstAndSecond},
    {"WORKDAY.INTL", ParamSet::kFirstAndSecond},
    {"YEARFRAC", ParamSet::kAll},
    {"YIELD", ParamSet::kAll},
    {"YIELDDISC", ParamSet::kAll},
    {"YIELDMAT", ParamSet::kAll},
};

constexpr bool paired_reference_functions_sorted() {
  for (std::size_t i = 1; i < sizeof(kPairedReferenceFunctions) / sizeof(kPairedReferenceFunctions[0]); ++i) {
    if (!(kPairedReferenceFunctions[i - 1].name < kPairedReferenceFunctions[i].name)) {
      return false;
    }
  }
  return true;
}
static_assert(paired_reference_functions_sorted(), "kPairedReferenceFunctions must stay sorted by name");

/// The parameters the function with canonical name `canonical` pairs across, or `ParamSet::kNone`.
constexpr ParamSet paired_reference_params(std::string_view canonical) noexcept {
  std::size_t first = 0;
  std::size_t last = sizeof(kPairedReferenceFunctions) / sizeof(kPairedReferenceFunctions[0]);
  while (first < last) {
    const std::size_t middle = first + (last - first) / 2;
    const int cmp = canonical.compare(kPairedReferenceFunctions[middle].name);
    if (cmp == 0) {
      return kPairedReferenceFunctions[middle].params;
    }
    if (cmp < 0) {
      last = middle;
    } else {
      first = middle + 1;
    }
  }
  return ParamSet::kNone;
}

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_PAIRED_REFERENCE_H_
