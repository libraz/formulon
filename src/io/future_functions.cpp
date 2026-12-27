//
// Implementation of the storage-prefix classifier. See
// `io/future_functions.h`.
//
// The enumeration is a single `|`-delimited blob rather than an array of
// string views: one contiguous literal costs no per-entry pointer pair
// and no load-time relocation, which matters at ~170 entries in the WASM
// data segment. Each blob is split once into a sorted table on first use and
// looked up by binary search under an ASCII case fold. Grouping is by the Excel release that introduced the
// function, which is what decides membership.
//
// Membership was checked against the `<f>` text of the Excel-authored
// workbooks under `tests/fixtures/excel/` and
// `tests/oracle/external/ironcalc/fixtures/`; names those files do not
// exercise are classified by introduction date.

#include "io/future_functions.h"

#include <algorithm>
#include <cstddef>
#include <initializer_list>
#include <string>
#include <string_view>
#include <vector>

#include "eval/builtin_names.h"
#include "parser/ast_format.h"
#include "parser/formula_prefix.h"
#include "utils/index_sort.h"
#include "utils/strings.h"

namespace formulon {
namespace io {
namespace {

/// Functions Excel stores with the `_xlfn.` prefix.
constexpr std::string_view kXlfnFunctions =
    "|"
    // Excel 2010.
    "AGGREGATE|BETA.DIST|BETA.INV|BINOM.DIST|BINOM.INV|CEILING.PRECISE|CHISQ.DIST|CHISQ.DIST.RT|CHISQ.INV|"
    "CHISQ.INV.RT|CHISQ.TEST|CONFIDENCE.NORM|CONFIDENCE.T|COVARIANCE.P|COVARIANCE.S|ERF.PRECISE|ERFC.PRECISE|"
    "EXPON.DIST|F.DIST|F.DIST.RT|F.INV|F.INV.RT|F.TEST|FLOOR.PRECISE|GAMMA.DIST|GAMMA.INV|GAMMALN.PRECISE|"
    "HYPGEOM.DIST|LOGNORM.DIST|LOGNORM.INV|MODE.MULT|MODE.SNGL|NEGBINOM.DIST|NORM.DIST|"
    "NORM.INV|NORM.S.DIST|NORM.S.INV|PERCENTILE.EXC|PERCENTILE.INC|PERCENTRANK.EXC|PERCENTRANK.INC|"
    "POISSON.DIST|QUARTILE.EXC|QUARTILE.INC|RANK.AVG|RANK.EQ|STDEV.P|STDEV.S|T.DIST|T.DIST.2T|T.DIST.RT|"
    "T.INV|T.INV.2T|T.TEST|VAR.P|VAR.S|WEIBULL.DIST|Z.TEST|"
    // Excel 2013.
    "ACOT|ACOTH|ARABIC|BASE|BINOM.DIST.RANGE|BITAND|BITLSHIFT|BITOR|BITRSHIFT|BITXOR|CEILING.MATH|COMBINA|"
    "COT|COTH|CSC|CSCH|DAYS|DECIMAL|ENCODEURL|FILTERXML|FLOOR.MATH|FORMULATEXT|GAMMA|GAUSS|IFNA|IMCOSH|IMCOT|"
    "IMCSC|IMCSCH|IMSEC|IMSECH|IMSINH|IMTAN|ISFORMULA|ISOWEEKNUM|MUNIT|NUMBERVALUE|PDURATION|PERMUTATIONA|"
    "PHI|RRI|SEC|SECH|SHEET|SHEETS|SKEW.P|UNICHAR|UNICODE|WEBSERVICE|XOR|"
    // Excel 2016.
    "CONCAT|FORECAST.ETS|FORECAST.ETS.CONFINT|FORECAST.ETS.SEASONALITY|FORECAST.ETS.STAT|FORECAST.LINEAR|IFS|"
    "MAXIFS|MINIFS|SWITCH|TEXTJOIN|"
    // Excel 2019 / Microsoft 365.
    "ANCHORARRAY|ARRAYTOTEXT|BYCOL|BYROW|CHOOSECOLS|CHOOSEROWS|COPILOT|DETECTLANGUAGE|DROP|EXPAND|GROUPBY|"
    "HSTACK|IMAGE|ISOMITTED|LAMBDA|LET|MAKEARRAY|MAP|PERCENTOF|PIVOTBY|RANDARRAY|REDUCE|REGEXEXTRACT|"
    "REGEXREPLACE|REGEXTEST|SCAN|SEQUENCE|SINGLE|SORTBY|STOCKHISTORY|TAKE|TEXTAFTER|TEXTBEFORE|TEXTSPLIT|"
    "TOCOL|TOROW|TRANSLATE|TRIMRANGE|UNIQUE|VALUETOTEXT|VSTACK|WRAPCOLS|WRAPROWS|XLOOKUP|XMATCH|"
    // The trim-reference operators `.:`, `:.`, `.:.`.
    "_TRO_ALL|_TRO_LEADING|_TRO_TRAILING|";

/// Functions Excel spells bare in the OOXML `<f>` text but has no
/// classic function id for, so an XLSB call to one has to go through the
/// hidden-name route. Kept apart from `kXlfnFunctions` because the two
/// answer different questions (see `xlsb_uses_hidden_name`); a name here
/// is NOT `_xlfn.`-prefixed in `<f>`.
///
/// Membership requires bytes decoded out of an Excel-produced workbook.
/// `ISO.CEILING` was observed in both containers from one workbook saved
/// twice by Excel 365: `xl/worksheets/sheet1.xml` holds
/// `<f>ISO.CEILING(4.3)</f>` with no `<definedNames>` element at all,
/// while the `.xlsb` sibling holds a `BrtName` spelling
/// `_xlfn.ISO.CEILING` and a cell stream of `PtgName`, `PtgNum`,
/// `PtgFuncVar(cparams=2, id=255)`.
/// `NETWORKDAYS.INTL` and `WORKDAY.INTL` are the same case: Excel 365
/// saves them bare in `<f>`, and its `.xlsb` saves name them
/// `_xlfn.NETWORKDAYS.INTL` / `_xlfn.WORKDAY.INTL` in `BrtName`.
/// So is `ECMA.CEILING`: `<f>ECMA.CEILING(4.3,-2)</f>` in `.xlsx`, and in
/// `.xlsb` a `BrtName` `_xlfn.ECMA.CEILING` with `PtgName`, `PtgNum`,
/// `PtgNum`, `PtgFuncVar(cparams=3, id=255)`.
constexpr std::string_view kXlsbHiddenNameFunctions = "|ECMA.CEILING|ISO.CEILING|NETWORKDAYS.INTL|WORKDAY.INTL|";

/// The subset Excel additionally marks worksheet-only, stored as
/// `_xlfn._xlws.<NAME>`. The sibling dynamic-array functions (SORTBY,
/// UNIQUE, SEQUENCE, ...) take the plain `_xlfn.` form; only these
/// carry the doubled prefix in Excel-authored files.
constexpr std::string_view kXlwsFunctions = "|FILTER|PY|SORT|";

/// Orders names by their ASCII-upper-folded bytes (a-z only), as `strings::to_ascii_upper` folds.
int CompareFolded(std::string_view a, std::string_view b) {
  const auto fold = [](char c) { return static_cast<unsigned char>(c >= 'a' && c <= 'z' ? c - ('a' - 'A') : c); };
  const std::size_t n = a.size() < b.size() ? a.size() : b.size();
  for (std::size_t i = 0; i < n; ++i) {
    const unsigned char x = fold(a[i]);
    const unsigned char y = fold(b[i]);
    if (x != y) {
      return x < y ? -1 : 1;
    }
  }
  return a.size() == b.size() ? 0 : (a.size() < b.size() ? -1 : 1);
}

bool FoldedLess(std::string_view a, std::string_view b) {
  return CompareFolded(a, b) < 0;
}

/// The entries of the `|`-delimited `blob`, sorted by `CompareFolded`.
std::vector<std::string_view> SortedBlobEntries(std::string_view blob) {
  std::vector<std::string_view> entries;
  for (std::size_t begin = 1U; begin < blob.size();) {
    const std::size_t end = blob.find('|', begin);
    entries.push_back(blob.substr(begin, end - begin));
    begin = end + 1U;
  }
  sort_by_index(entries, FoldedLess);
  return entries;
}

/// True when the sorted `entries` hold `name`, ignoring ASCII case.
bool SortedContains(const std::vector<std::string_view>& entries, std::string_view name) {
  const auto it = std::lower_bound(entries.begin(), entries.end(), name, FoldedLess);
  return it != entries.end() && CompareFolded(*it, name) == 0;
}

/// True when the `|`-delimited `Blob` lists `name` as a whole entry, ignoring ASCII case. The blob is split and
/// sorted once, on first use.
template <const std::string_view* Blob>
bool BlobContains(std::string_view name) {
  static const std::vector<std::string_view> entries = SortedBlobEntries(*Blob);
  return SortedContains(entries, name);
}

}  // namespace

parser::StoragePrefixKind classify_storage_prefix(std::string_view canonical_name) {
  if (BlobContains<&kXlwsFunctions>(canonical_name)) {
    return parser::StoragePrefixKind::XlfnXlws;
  }
  if (BlobContains<&kXlfnFunctions>(canonical_name)) {
    return parser::StoragePrefixKind::Xlfn;
  }
  return parser::StoragePrefixKind::None;
}

std::string storage_function_name(std::string_view canonical_name) {
  const std::string upper = strings::to_ascii_upper(canonical_name);
  switch (classify_storage_prefix(upper)) {
    case parser::StoragePrefixKind::XlfnXlws:
      return std::string(parser::kFnWsPrefix) + upper;
    case parser::StoragePrefixKind::Xlfn:
      return std::string("_xlfn.") + upper;
    case parser::StoragePrefixKind::None:
      break;
  }
  return upper;
}

std::string storage_call_name(std::string_view name) {
  switch (classify_storage_prefix(name)) {
    case parser::StoragePrefixKind::XlfnXlws:
      return std::string(parser::kFnWsPrefix) + std::string(name);
    case parser::StoragePrefixKind::Xlfn:
      return std::string("_xlfn.") + std::string(name);
    case parser::StoragePrefixKind::None:
      break;
  }
  return std::string(name);
}

bool call_binds_builtin(ExcelHost host, std::string_view name) {
  return eval::resolve_builtin_function_name(name, host) != nullptr;
}

bool stored_call_is_builtin(std::string_view name) {
  return eval::builtin_on_every_host(name);
}

bool xlsb_uses_hidden_name(std::string_view canonical_name) {
  return BlobContains<&kXlsbHiddenNameFunctions>(canonical_name);
}

bool has_storage_prefix(std::string_view canonical_name) {
  return classify_storage_prefix(canonical_name) != parser::StoragePrefixKind::None ||
         xlsb_uses_hidden_name(canonical_name);
}

void for_each_storage_prefixed_name(void (*visit)(std::string_view name, void* context), void* context) {
  for (const std::string_view blob : {kXlfnFunctions, kXlwsFunctions, kXlsbHiddenNameFunctions}) {
    for (std::size_t begin = 1U; begin < blob.size();) {
      const std::size_t end = blob.find('|', begin);
      visit(blob.substr(begin, end - begin), context);
      begin = end + 1U;
    }
  }
}

bool host_absent_future_call(ExcelHost host, std::string_view name) {
  return classify_storage_prefix(name) == parser::StoragePrefixKind::Xlfn &&
         eval::resolve_builtin_function_name(name, host) == nullptr &&
         eval::resolve_builtin_function_name(name, ExcelHost::kWin365) != nullptr;
}

namespace {

// True when some host lacks the `_xlfn.` function `name` (only Mac lacks any).
bool absent_on_some_host(std::string_view name) {
  return host_absent_future_call(ExcelHost::kMac365, name);
}

std::string mac_storage_call_name(std::string_view name) {
  return absent_on_some_host(name) ? std::string(name) : storage_call_name(name);
}

}  // namespace

bool stored_prefix_strips_on_read(std::string_view canonical_name) {
  return has_storage_prefix(canonical_name) && !absent_on_some_host(canonical_name);
}

bool (*loaded_prefix_filter(ExcelHost host))(std::string_view) {
  return host == ExcelHost::kMac365 ? &stored_prefix_strips_on_read : &has_storage_prefix;
}

std::string spell_loaded_host_calls(std::string_view formula, ExcelHost host) {
  return host == ExcelHost::kMac365 ? std::string(formula)
                                    : parser::spell_bare_calls_as_udf(formula, &absent_on_some_host);
}

parser::StorageFunctionNameSpeller storage_call_speller(ExcelHost host) {
  return host == ExcelHost::kMac365 ? &mac_storage_call_name : &storage_call_name;
}

bool bare_call_reads_as_udf(std::string_view name) {
  const std::string upper = strings::to_ascii_upper(name);
  return classify_storage_prefix(upper) == parser::StoragePrefixKind::Xlfn && upper != parser::kAnchorArrayFn &&
         !absent_on_some_host(upper);
}

std::string function_value_storage_name(std::string_view name) {
  return "_xleta." + strings::to_ascii_upper(name);
}

std::string xlsb_hidden_function_name(std::string_view canonical_name) {
  const std::string upper = strings::to_ascii_upper(canonical_name);
  if (classify_storage_prefix(upper) != parser::StoragePrefixKind::None) {
    return storage_function_name(upper);
  }
  return std::string("_xlfn.") + upper;
}

}  // namespace io
}  // namespace formulon
